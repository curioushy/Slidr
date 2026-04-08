VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CAppEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ============================================================
' CAppEvents.cls — Application-Level Event Handler
' ============================================================
' Routes selection changes to MRibbonUI for ribbon state updates.

Public WithEvents App As Application

Private Sub App_WindowSelectionChange(ByVal Sel As Selection)
    ' Reserved for future selection-driven panel updates
End Sub
