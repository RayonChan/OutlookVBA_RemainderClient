VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} CalPickerForm 
   Caption         =   "UserForm1"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   468
   ClientWidth     =   4560
   OleObjectBlob   =   "CalPickerForm.frx":0000
   StartUpPosition =   1  '©ÒÄÝµרµ¡¤¤¥¡
End
Attribute VB_Name = "CalPickerForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' CalPickerForm  ¡X  VBA UserForm date picker (modeless)
' ¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w
' SETUP  (one file ¡X no class modules needed)
'
'   1. Insert > UserForm, set Name = CalPickerForm
'   2. Leave the designer canvas blank ¡X all controls are built in code
'   3. Ctrl+A in the code window, paste this file
'
' REQUIRES: client.bas  (IsPublicHoliday + gPublicHolidays + LoadPublicHolidays)
'
' USAGE from UserForm7.OpenCalendarForField():
'   CalPickerForm.InitFor minDate, existingDateStr, fieldNumber
'   CalPickerForm.Left = anchorX
'   CalPickerForm.Top  = anchorY
'   CalPickerForm.Show vbModeless        ' returns immediately
'   ' result comes back via UserForm7.OnDatePicked(fieldNumber, selectedDate)
' ¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w

Option Explicit

' ¢w¢w Public interface ¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w
Public selectedDate As String

' ¢w¢w Layout constants ¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w
Private Const CW  As Integer = 36   ' cell width
Private Const ch  As Integer = 31   ' cell height
Private Const LX  As Integer = 8    ' left padding (also used as right padding via form width)
Private Const GY  As Integer = 52   ' grid top (below header + day-name row)
Private Const txH As Integer = 0    ' unused placeholder; actual value measured at runtime

' ¢w¢w State ¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w
Private mYear     As Integer
Private mMonth    As Integer
Private mSel      As Date
Private mHasSel   As Boolean
Private mMinDt    As Date
Private mDts(41)  As Date
Private mFieldNum As Integer   ' echoed back in OnDatePicked callback
Private mDone     As Boolean   ' guards against double-callback on close
Private mBusy     As Boolean   ' re-entrancy guard for modeless message-pump
Private mFormBuilt As Boolean

' ¢w¢w WithEvents handles (set in BuildForm; VBA wires events by name) ¢w¢w
Private WithEvents mBtnPrev  As MSForms.label        ' ¡פ prev-month arrow
Attribute mBtnPrev.VB_VarHelpID = -1
Private WithEvents mBtnNext  As MSForms.label        ' ¡ץ next-month arrow
Attribute mBtnNext.VB_VarHelpID = -1
'Private WithEvents mImgGrid  As MSForms.Image       ' Not support remote RDP, need to replace to mCellHandlers instead
Private mCellHandlers As Collection
Private WithEvents mLblMth   As MSForms.label        ' "July 2026 ¡¿" ¡X click opens picker
Attribute mLblMth.VB_VarHelpID = -1
Private WithEvents mLstMonth As MSForms.ListBox      ' month/year dropdown
Attribute mLstMonth.VB_VarHelpID = -1
Private WithEvents mLnkClear As MSForms.label        ' "Clear" text link
Attribute mLnkClear.VB_VarHelpID = -1
Private WithEvents mLnkWeek  As MSForms.label        ' "1 week later" text link
Attribute mLnkWeek.VB_VarHelpID = -1

' ¢w¢w Colors ¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w
Private cBg   As Long
Private cText As Long
Private cMut  As Long
Private cBlk  As Long
Private cRed  As Long
Private cSel  As Long
Private cSTx  As Long
Private cTod  As Long
Private cSep  As Long

' שששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששש
' Public API
' שששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששש

' Call before every Show.
' fieldNum is returned to UserForm7.OnDatePicked when the user finishes.
Public Sub InitFor(minDt As Date, exDt As String, fieldNum As Integer)
    mFieldNum = fieldNum
    mDone = False
    mMinDt = IIf(minDt = 0, Date, minDt)
    mHasSel = False
    If exDt <> "" And IsDate(exDt) Then
        mSel = CDate(exDt)
        mHasSel = True
        mYear = Year(mSel)
        mMonth = Month(mSel)
    Else
        mYear = Year(mMinDt)
        mMonth = Month(mMinDt)
    End If
    If gPublicHolidays Is Nothing Then
        LoadPublicHolidays
'    ElseIf gPublicHolidays.count = 0 Then
'        LoadPublicHolidays
    End If
    selectedDate = ""
    If mLstMonth.Visible Then mLstMonth.Visible = False
    DrawCal
End Sub

' שששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששש
' Form lifecycle
' שששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששש

Private Sub UserForm_Initialize()
    SetColors
    Me.Caption = "Select Date"
    Me.Width = 276
    Me.Height = 280
    Me.BackColor = cBg
    BuildForm
End Sub

' X button or Unload ¡X send cancel callback if not already sent
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    SendCallback ""
End Sub

Private Sub SetColors()
    cBg = RGB(255, 255, 255)
    cText = RGB(51, 51, 51)
    cMut = RGB(204, 204, 204)
    cBlk = RGB(180, 180, 180)
    cRed = RGB(211, 47, 47)
    cSel = RGB(26, 115, 232)
    cSTx = RGB(255, 255, 255)
    cTod = RGB(232, 240, 254)
    cSep = RGB(238, 238, 238)
End Sub

Private Sub BuildForm()
    Dim c As Integer, r As Integer, i As Integer
    Dim bg As MSForms.label
    Dim dc As MSForms.label
    Dim cellHandler As clsCalDay
    
    ' Build once only, exit if built
    If mFormBuilt Then Exit Sub
    mFormBuilt = True

    ' Measure rendered text heights at runtime (DPI/font-agnostic)
    Me.Controls.Add "Forms.Label.1", "m_tmp", False
    Dim txH As Integer
    With Me.Controls("m_tmp")
        .Caption = "0": .Font.Size = 12
        .WordWrap = False: .AutoSize = True
        txH = .Height
    End With
    Me.Controls.Remove "m_tmp"
    If txH <= 0 Or txH >= ch Then txH = ch - 4

    ' Measure widest dropdown entry to auto-size the ListBox
    Me.Controls.Add "Forms.Label.1", "m_tmp2", False
    Dim lstW As Integer
    With Me.Controls("m_tmp2")
        .Caption = "September 2026"   ' longest English month+year string
        .Font.Size = 12: .WordWrap = False: .AutoSize = True
        lstW = .Width
    End With
    Me.Controls.Remove "m_tmp2"
    lstW = lstW + 40   ' pad for ListBox internal margins + scrollbar
    If lstW > 7 * CW Then lstW = 7 * CW

    ' Header: "Month Year" on left, prev/next on right
    Set mLblMth = Me.Controls.Add("Forms.Label.1", "lblMth", True)
    With mLblMth
        .Left = LX: .Top = 8: .Width = 206: .Height = 22
        .TextAlign = fmTextAlignLeft
        .Font.Bold = True: .Font.Size = 12
        .ForeColor = cText
        .BackColor = cBg: .BackStyle = fmBackStyleOpaque
    End With

    Set mBtnPrev = Me.Controls.Add("Forms.Label.1", "btnPrev", True)
    With mBtnPrev
        .Left = 218: .Top = 8: .Width = 22: .Height = 22
        .Caption = ChrW(9664): .TextAlign = fmTextAlignCenter
        .Font.Size = 10: .ForeColor = RGB(80, 80, 80)
        .BackColor = cBg: .BackStyle = fmBackStyleOpaque
    End With

    Set mBtnNext = Me.Controls.Add("Forms.Label.1", "btnNext", True)
    With mBtnNext
        .Left = 244: .Top = 8: .Width = 22: .Height = 22
        .Caption = ChrW(9654): .TextAlign = fmTextAlignCenter
        .Font.Size = 10: .ForeColor = RGB(80, 80, 80)
        .BackColor = cBg: .BackStyle = fmBackStyleOpaque
    End With

    ' Day-name row
    Dim dn(6) As String
    dn(0) = "Su": dn(1) = "Mo": dn(2) = "Tu": dn(3) = "We"
    dn(4) = "Th": dn(5) = "Fr": dn(6) = "Sa"
    For c = 0 To 6
        With Me.Controls.Add("Forms.Label.1", "hdr" & c, True)
            .Left = LX + c * CW: .Top = 35: .Width = CW: .Height = 14
            .Caption = dn(c): .TextAlign = fmTextAlignCenter
            .Font.Size = 10: .ForeColor = RGB(136, 136, 136)
            .BackColor = cBg: .BackStyle = fmBackStyleOpaque
        End With
    Next c

    ' Day cells: two layers so text is vertically centred + direct click handlers (RDP fix)
    Set mCellHandlers = New Collection
    For r = 0 To 5
        For c = 0 To 6
            i = r * 7 + c
            ' Background swatch (full cell)
            Set bg = Me.Controls.Add("Forms.Label.1", "bg" & i, True)
            With bg
                .Left = LX + c * CW: .Top = GY + r * ch
                .Width = CW: .Height = ch
                .Caption = ""
                .BackStyle = fmBackStyleOpaque: .BackColor = cBg
            End With
            ' Text label (vertically centred within the cell)
            Set dc = Me.Controls.Add("Forms.Label.1", "dc" & i, True)
            With dc
                .Left = LX + c * CW
                .Top = GY + r * ch + (ch - txH) \ 2
                .Width = CW: .Height = txH
                .TextAlign = fmTextAlignCenter: .Font.Size = 12
                .BackStyle = fmBackStyleTransparent
                .ForeColor = cText: .WordWrap = False
            End With

            ' Bind direct click handler (replaces transparent imgGrid)
            Set cellHandler = New clsCalDay
            Set cellHandler.bgLbl = bg
            Set cellHandler.txtLbl = dc
            cellHandler.CellIndex = i
            'Set cellHandler.ParentForm = Me
            mCellHandlers.Add cellHandler
        Next c
    Next r

    ' Month/year dropdown (hidden until lblMth is clicked)
    Me.Controls.Add "Forms.ListBox.1", "lstMonth", True
    With Me.Controls("lstMonth")
        .Left = LX: .Top = 32
        .Width = lstW: .Height = 150
        .Font.Size = 12
        .BackColor = cBg: .ForeColor = cText
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = cSep
        .Visible = False
    End With
    Set mLstMonth = Me.Controls("lstMonth")

    ' Separator
    Dim sepY As Integer: sepY = GY + 6 * ch + 4
    With Me.Controls.Add("Forms.Label.1", "lblSep", True)
        .Left = LX: .Top = sepY: .Width = 7 * CW: .Height = 1
        .Caption = "": .BackColor = cSep: .BackStyle = fmBackStyleOpaque
    End With

    ' Footer: "Clear" link (left) + "1 week later" link (right)
    Dim fY As Integer: fY = sepY + 6
    Set mLnkClear = Me.Controls.Add("Forms.Label.1", "lnkClear", True)
    With mLnkClear
        .Left = LX: .Top = fY: .Width = 56: .Height = 18
        .Caption = "Clear"
        .Font.Size = 11: .ForeColor = RGB(120, 120, 120)
        .BackColor = cBg: .BackStyle = fmBackStyleOpaque
    End With

    Set mLnkWeek = Me.Controls.Add("Forms.Label.1", "lnkWeek", True)
    With mLnkWeek
        .Left = LX + 7 * CW - 96: .Top = fY: .Width = 96: .Height = 18
        .Caption = "1 week later"
        .Font.Size = 11: .ForeColor = cSel
        .BackColor = cBg: .BackStyle = fmBackStyleOpaque
        .TextAlign = fmTextAlignRight
    End With

    ' Expand form height so footer is never clipped (title bar height varies by Windows/DPI)
    Dim neededInner As Single
    neededInner = fY + 18 + 10   ' footer bottom + 10pt bottom margin
    If Me.InsideHeight < neededInner Then
        Me.Height = Me.Height + (neededInner - Me.InsideHeight)
    End If
End Sub


' שששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששש
' Control events
' שששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששש

Private Sub mBtnPrev_Click()
    If mBusy Then Exit Sub
    If mLstMonth.Visible Then mLstMonth.Visible = False: Exit Sub
    mBusy = True
    mMonth = mMonth - 1
    If mMonth < 1 Then mMonth = 12: mYear = mYear - 1
    DrawCal
    mBusy = False
End Sub

Private Sub mBtnNext_Click()
    If mBusy Then Exit Sub
    If mLstMonth.Visible Then mLstMonth.Visible = False: Exit Sub
    mBusy = True
    mMonth = mMonth + 1
    If mMonth > 12 Then mMonth = 1: mYear = mYear + 1
    DrawCal
    mBusy = False
End Sub

Private Sub mLnkClear_Click()
    mHasSel = False
    mSel = 0
    selectedDate = ""
    DrawCal
End Sub

Private Sub mLnkWeek_Click()
    Dim target As Date: target = Date + 7
    If target < mMinDt Then target = mMinDt
    ' Advance past weekends and public holidays (cap at 30 iterations)
    Dim safety As Integer: safety = 0
    Dim wday As Integer
    Do While safety < 30
        wday = Weekday(target, vbSunday)
        If wday = 1 Or wday = 7 Or IsPublicHoliday(target) Then
            target = target + 1
            safety = safety + 1
        Else
            Exit Do
        End If
    Loop
    mSel = target: mHasSel = True
    mYear = Year(mSel): mMonth = Month(mSel)
    selectedDate = Format(mSel, "MM/DD/YYYY")
    Me.Hide
    SendCallback selectedDate
End Sub

'Updated on 20261119 for RDP issue
'Private Sub mImgGrid_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, _
'                               ByVal X As Single, ByVal Y As Single)
'    If mLstMonth.Visible Then mLstMonth.Visible = False: Exit Sub
'    If Button <> 1 Then Exit Sub
'    Dim col As Integer: col = Int(X / CW)
'    Dim row As Integer: row = Int(Y / CH)
'    If col < 0 Or col > 6 Or row < 0 Or row > 5 Then Exit Sub
'    Dim d As Date: d = mDts(row * 7 + col)
'    If Month(d) <> mMonth Or Year(d) <> mYear Then Exit Sub
'    If d < mMinDt Then Exit Sub
'    If Weekday(d, vbSunday) = 1 Or Weekday(d, vbSunday) = 7 Then Exit Sub
'    If IsPublicHoliday(d) Then Exit Sub
'    mSel = d: mHasSel = True
'    selectedDate = Format(mSel, "MM/DD/YYYY")
'    Me.Hide
'    SendCallback selectedDate
'End Sub

Public Sub HandleCellClick(ByVal idx As Integer)
    Dim stepName As String
    On Error GoTo ErrCell

    stepName = "check mLstMonth"
    If Not mLstMonth Is Nothing Then
        If mLstMonth.Visible Then mLstMonth.Visible = False: Exit Sub
    End If

    stepName = "read mDts"
    If idx < 0 Or idx > 41 Then Exit Sub
    Dim d As Date: d = mDts(idx)
    If Month(d) <> mMonth Or Year(d) <> mYear Then Exit Sub
    If d < mMinDt Then Exit Sub
    If Weekday(d, vbSunday) = 1 Or Weekday(d, vbSunday) = 7 Then Exit Sub
    If IsPublicHoliday(d) Then Exit Sub

    stepName = "set selectedDate"
    mSel = d: mHasSel = True
    selectedDate = Format(mSel, "MM/DD/YYYY")

    stepName = "Hide and SendCallback"
    Me.Hide
    SendCallback selectedDate
    Exit Sub

ErrCell:
    MsgBox "HandleCellClick failed at [" & stepName & "]: " & Err.Description & " (Err " & Err.Number & ")", vbCritical
End Sub
'End of Updated on 20261119 for RDP issue


' ¢w¢w Month/year picker ¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w¢w

Private Sub mLblMth_Click()
    If mLstMonth.Visible Then
        mLstMonth.Visible = False
    Else
        ShowMonthPicker
    End If
End Sub

Private Sub mLstMonth_Click()
    If mLstMonth.ListIndex < 0 Then Exit Sub
    Dim val As String: val = mLstMonth.Value
    ' Format: "September 2026" ¡X split on last space
    Dim spacePos As Integer: spacePos = InStrRev(val, " ")
    If spacePos = 0 Then Exit Sub
    Dim monthName As String: monthName = Trim(Left(val, spacePos - 1))
    mYear = CInt(Trim(Mid(val, spacePos + 1)))
    Dim m As Integer
    For m = 1 To 12
        If EngMonth(m) = monthName Then mMonth = m: Exit For
    Next m
    mLstMonth.Visible = False
    DrawCal
End Sub


Private Sub ShowMonthPicker()
    Dim endDt  As Date:    endDt = DateAdd("yyyy", 2, mMinDt)
    Dim cur    As Date:    cur = DateSerial(Year(mMinDt), Month(mMinDt), 1)
    Dim selIdx As Integer: selIdx = -1
    Dim idx    As Integer: idx = 0

    mLstMonth.Clear
    Do While cur <= endDt
        mLstMonth.AddItem EngMonth(Month(cur)) & " " & CStr(Year(cur))
        If Year(cur) = mYear And Month(cur) = mMonth Then selIdx = idx
        cur = DateAdd("m", 1, cur)
        idx = idx + 1
    Loop
    If selIdx >= 0 Then mLstMonth.ListIndex = selIdx

    mLstMonth.Visible = True
    Me.Controls("lstMonth").ZOrder 0   ' bring above imgGrid
End Sub

' שששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששש
' Callback helper
' שששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששש

Private Sub SendCallback(ByVal valStr As String)
    On Error Resume Next
    UserForm7.OnDatePicked mFieldNum, valStr
    If Err.Number <> 0 Then
        MsgBox "SendCallback error: " & Err.Description & " (Err " & Err.Number & ")", vbCritical
    End If
    On Error GoTo 0
End Sub

' שששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששש
' Calendar drawing
' שששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששש

Private Sub DrawCal()
    ' ChrW(9660)=¡¿, ChrW(24180)=¦~ ¡X format: "2026¦~¤E¤כ ¡¿"
    mLblMth.Caption = EngMonth(mMonth) & " " & CStr(mYear) & "  " & ChrW(9660)

    Dim first As Date:    first = DateSerial(mYear, mMonth, 1)
    Dim dow   As Integer: dow = Weekday(first, vbSunday) - 1
    Dim today As Date:    today = Date
    Dim i     As Integer

    For i = 0 To 41
        Dim d   As Date:    d = DateSerial(mYear, mMonth, i - dow + 1)
        mDts(i) = d

        Dim bgLbl As MSForms.label: Set bgLbl = Me.Controls("bg" & i)
        Dim lbl   As MSForms.label: Set lbl = Me.Controls("dc" & i)
        lbl.Caption = CStr(Day(d))
        lbl.Font.Bold = False

        Dim inM  As Boolean: inM = (Month(d) = mMonth And Year(d) = mYear)
        Dim past As Boolean: past = (d < mMinDt)
        Dim wknd As Boolean: wknd = (Weekday(d, vbSunday) = 1 Or Weekday(d, vbSunday) = 7)
        Dim hol  As Boolean: hol = IsPublicHoliday(d)

        Dim isSel As Boolean: isSel = (mHasSel And d = mSel)
        Dim isTod As Boolean: isTod = (d = today)
        Dim cellBg As Long, cellFg As Long
        If Not inM Then
            cellBg = cBg:  cellFg = cMut
        ElseIf isSel Then
            cellBg = cSel: cellFg = cSTx: lbl.Font.Bold = True
        ElseIf isTod Then
            cellBg = RGB(255, 230, 0): cellFg = cText: lbl.Font.Bold = True
        ElseIf past Then
            cellBg = cBg:  cellFg = cBlk
        ElseIf wknd Or hol Then
            cellBg = cBg:  cellFg = cRed
        Else
            cellBg = cBg:  cellFg = cText
        End If

        bgLbl.BackColor = cellBg
        bgLbl.BorderStyle = 0
        lbl.ForeColor = cellFg
    Next i
End Sub

' שששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששש
' Helpers
' שששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששששש

Private Function EngMonth(m As Integer) As String
    Select Case m
        Case 1:  EngMonth = "January"
        Case 2:  EngMonth = "February"
        Case 3:  EngMonth = "March"
        Case 4:  EngMonth = "April"
        Case 5:  EngMonth = "May"
        Case 6:  EngMonth = "June"
        Case 7:  EngMonth = "July"
        Case 8:  EngMonth = "August"
        Case 9:  EngMonth = "September"
        Case 10: EngMonth = "October"
        Case 11: EngMonth = "November"
        Case 12: EngMonth = "December"
        Case Else: EngMonth = CStr(m)
    End Select
End Function


