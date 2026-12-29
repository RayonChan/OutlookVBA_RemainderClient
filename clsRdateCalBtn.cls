VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsRdateCalBtn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents BtnLabel As MSForms.label
Attribute BtnLabel.VB_VarHelpID = -1
Public FieldNumber As Integer
Public ParentForm As UserForm7

Private Sub BtnLabel_Click()
    If Not ParentForm Is Nothing Then
        ParentForm.OpenCalendarForField FieldNumber
    End If
End Sub

Private Sub BtnLabel_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    BtnLabel.BackColor = &HE2E8F0
End Sub

