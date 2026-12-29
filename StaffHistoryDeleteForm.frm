VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} StaffHistoryDeleteForm 
   Caption         =   "Delete Person"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   468
   ClientWidth     =   4560
   OleObjectBlob   =   "StaffHistoryDeleteForm.frx":0000
   StartUpPosition =   1  '©ÒÄÝµøµ¡¤¤¥¡
End
Attribute VB_Name = "StaffHistoryDeleteForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit

Private WithEvents mStaffHistoryList As MSForms.ListBox
Attribute mStaffHistoryList.VB_VarHelpID = -1
Private WithEvents mConfirmButton As MSForms.CommandButton
Attribute mConfirmButton.VB_VarHelpID = -1
Private WithEvents mCancelButton As MSForms.CommandButton
Attribute mCancelButton.VB_VarHelpID = -1
Private mEmptyMessage As MSForms.label

Private Sub UserForm_Initialize()
    Me.Caption = "Delete Person"
    Me.Width = 360
    Me.Height = 270
    Me.StartUpPosition = 1

    BuildControls
    LoadHistory
End Sub

Private Sub BuildControls()
    Dim instructions As MSForms.label

    Set instructions = Me.Controls.Add("Forms.Label.1", "lblInstructions", True)
    With instructions
        .Caption = "Select one saved person, then click Confirm Delete."
        .Left = 12
        .Top = 12
        .Width = 330
        .Height = 20
    End With

    Set mStaffHistoryList = Me.Controls.Add("Forms.ListBox.1", "lstStaffHistory", True)
    With mStaffHistoryList
        .Left = 12
        .Top = 40
        .Width = 330
        .Height = 150
        .IntegralHeight = False
        .MultiSelect = fmMultiSelectSingle
    End With

    Set mEmptyMessage = Me.Controls.Add("Forms.Label.1", "lblEmptyHistory", True)
    With mEmptyMessage
        .Caption = "No saved staff names."
        .Left = 20
        .Top = 95
        .Width = 310
        .Height = 20
        .TextAlign = fmTextAlignCenter
        .Visible = False
    End With

    Set mConfirmButton = Me.Controls.Add("Forms.CommandButton.1", "cmdConfirmDelete", True)
    With mConfirmButton
        .Caption = "Confirm Delete"
        .Left = 112
        .Top = 205
        .Width = 110
        .Height = 28
        .Enabled = False
    End With

    Set mCancelButton = Me.Controls.Add("Forms.CommandButton.1", "cmdCancel", True)
    With mCancelButton
        .Caption = "Exit"
        .Left = 232
        .Top = 205
        .Width = 80
        .Height = 28
    End With
End Sub

Private Sub LoadHistory()
    Dim history As Variant
    Dim historyUpperBound As Long
    Dim i As Long

    On Error GoTo LoadFailed
    mStaffHistoryList.Clear
    history = UserForm7.GetStaffHistoryForDeletion()

    On Error Resume Next
    Err.Clear
    historyUpperBound = UBound(history)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        mEmptyMessage.Visible = True
        mConfirmButton.Enabled = False
        Exit Sub
    End If
    On Error GoTo LoadFailed

    For i = 0 To historyUpperBound
        mStaffHistoryList.AddItem CStr(history(i))
    Next i

    mStaffHistoryList.ListIndex = -1
    mEmptyMessage.Visible = (mStaffHistoryList.ListCount = 0)
    mConfirmButton.Enabled = (mStaffHistoryList.ListIndex >= 0)
    Exit Sub

LoadFailed:
    MsgBox "Could not load saved staff names: " & Err.Description, vbExclamation, "Staff History"
End Sub

Private Sub mStaffHistoryList_Change()
    mConfirmButton.Enabled = (mStaffHistoryList.ListIndex >= 0)
End Sub

Private Sub mConfirmButton_Click()
    Dim staffName As String

    If mStaffHistoryList.ListIndex < 0 Then
        MsgBox "Select one saved person to delete.", vbInformation, "Staff History"
        Exit Sub
    End If

    staffName = CStr(mStaffHistoryList.List(mStaffHistoryList.ListIndex))
    On Error GoTo DeleteFailed

    If UserForm7.RemoveStaffFromHistory(staffName) Then
        LoadHistory
        MsgBox "Deleted saved person: " & staffName, vbInformation, "Staff History"
    Else
        LoadHistory
        MsgBox "That person is no longer in saved staff history.", vbInformation, "Staff History"
    End If
    Exit Sub

DeleteFailed:
    MsgBox "Could not delete the saved person: " & Err.Description, vbExclamation, "Staff History"
End Sub

Private Sub mCancelButton_Click()
    Unload Me
End Sub
