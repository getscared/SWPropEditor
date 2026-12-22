VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsEditBtn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Event handler for the "..." (edit list) buttons created at run time on frmProps
Public WithEvents Btn As MSForms.CommandButton
Public Idx As Long
Public Owner As frmProps

Private Sub Btn_Click()
    Owner.EditList Idx
End Sub
