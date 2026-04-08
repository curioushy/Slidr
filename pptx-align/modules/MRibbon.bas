Attribute VB_Name = "MRibbon"
Option Explicit

' ============================================================
' MRibbon.bas — Entry Points
' ============================================================
' Auto_Open initialises the app event hook and shows the panel.
' TogglePanel can be assigned to a Quick Access Toolbar button.

Private mAppEvents As CAppEvents

Public Sub Auto_Open()
    InitAppEvents
End Sub

Public Sub Auto_Close()
    On Error Resume Next
    Unload UFResults
    Unload UFStyles
    Set mAppEvents = Nothing
    On Error GoTo 0
End Sub

Private Sub InitAppEvents()
    If mAppEvents Is Nothing Then
        Set mAppEvents = New CAppEvents
        Set mAppEvents.App = Application
    End If
End Sub
