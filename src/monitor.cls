VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Monitor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents Process As Application
Attribute Process.VB_VarHelpID = -1

Private Sub Process_WindowSelectionChange(ByVal target As Selection)

    On Error Resume Next

    If Not UI Is Nothing Then

        UI.InvalidateControl "ebTimeSlide"

    End If

    On Error GoTo 0

End Sub