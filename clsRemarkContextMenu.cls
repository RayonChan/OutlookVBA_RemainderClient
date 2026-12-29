VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsRemarkContextMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Private WithEvents mTextBox As MSForms.TextBox
Attribute mTextBox.VB_VarHelpID = -1

Public Sub Initialize(ByVal targetTextBox As MSForms.TextBox)
    If targetTextBox Is Nothing Then
        Err.Raise vbObjectError + 601, "clsRemarkContextMenu.Initialize", _
                  "A Remark text box is required."
    End If

    Set mTextBox = targetTextBox
End Sub

Private Sub mTextBox_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, _
                             ByVal X As Single, ByVal Y As Single)
    If Button = 2 Then Call client.ShowRemarkContextMenu(mTextBox)
End Sub
