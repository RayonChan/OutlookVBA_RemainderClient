VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCalDay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Public WithEvents bgLbl As MSForms.label
Attribute bgLbl.VB_VarHelpID = -1
Public WithEvents txtLbl As MSForms.label
Attribute txtLbl.VB_VarHelpID = -1
Public CellIndex As Integer

Private Sub bgLbl_Click()
    CalPickerForm.HandleCellClick CellIndex
End Sub

Private Sub txtLbl_Click()
    CalPickerForm.HandleCellClick CellIndex
End Sub
