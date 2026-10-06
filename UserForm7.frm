VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm7 
   Caption         =   "Please Iuput  Month/Day AND Remarks"
   ClientHeight    =   9405.001
   ClientLeft      =   105
   ClientTop       =   450
   ClientWidth     =   16110
   OleObjectBlob   =   "UserForm7.frx":0000
   StartUpPosition =   1  '所屬視窗中央
End
Attribute VB_Name = "UserForm7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Start to add global lock on 20261005
'Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
'Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
'Private Const GWLP_HWNDPARENT As Long = -8

' To chase which email window to open this form
'Public TargetMailCaption As String

Public m_foundReply As Boolean
'Public ojbInspectors As Outlook.Inspectors
'Public m_ojbInspector As Outlook.inspector
Public m_TargetMail As Outlook.MailItem

'End to add global lock on 20261005



Public Form_Number_onfocus As String
Public CalendarIsOpen As Boolean

' Variables to track the triggering window context
Public TriggeringInspector As Outlook.inspector
Public TriggeringWindowHandle As LongPtr

Public R_rec_A

Public FormOpenYear As Integer

' Available prefixes for remarks - add new prefixes here for future expansion
Private Const AVAILABLE_PREFIXES As String = "QT-,RECAP-"
Private Const PREFIX_SEPARATOR As String = ","

' Flag to control TIXI line insertion position
' True = insert at top of email body (above existing content)
' False = insert at cursor position
Private Const INSERT_TIXI_AT_TOP As Boolean = True

' Windows API declarations for window management
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function BringWindowToTop Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function GetWindowText Lib "user32" Alias "GetWindowTextA" (ByVal hWnd As LongPtr, ByVal lpString As String, ByVal cch As Long) As Long
Private Declare PtrSafe Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hWnd As LongPtr, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
Private Declare PtrSafe Function EnumWindows Lib "user32" (ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, lpdwProcessId As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long

' Constants for ShowWindow
Private Const SW_RESTORE = 9
Private Const SW_SHOW = 5

' Staff history and autocomplete constants
' Registry path: HKEY_CURRENT_USER\Software\VB and VBA Program Settings\TIXI_Reminder\StaffHistory
Private Const STAFF_HISTORY_SECTION As String = "TIXI_Reminder"
Private Const STAFF_HISTORY_KEY_PREFIX As String = "StaffHistory_"   ' legacy per-index keys (migrated on first load)
Private Const STAFF_HISTORY_LIST_KEY As String = "StaffHistoryList"  ' current: whole list in ONE tab-delimited value
Private Const STAFF_HISTORY_MAX_COUNT As Integer = 20

' ============================================================================
' VERBOSE LOGGING
' ============================================================================
' Per-item tracing (every history entry written, every sort swap) was the bulk of
' the ~200 Debug.Print calls issued on each OK click, and Debug.Print flushes
' synchronously — it was a measurable part of the delay.
'
' Set to True while diagnosing a problem.  Section markers, results and errors
' are logged unconditionally either way, so normal troubleshooting still works
' with this off.
' (DebugLog itself is defined further down — VBA requires every module-level
'  declaration to precede all procedures.)
' Per-keystroke AutoComplete[...] tracing goes through DebugLog, which prints
' nothing while this is False.  Flip to True when diagnosing autocomplete - the
' trace shows which tier matched WHICH entry and what the control displayed,
' which is how the .Text-assignment casing snap was caught on 2026-08-06.
Private Const VERBOSE_LOGGING As Boolean = False

' ============================================================================
' PERFORMANCE TRACING
' ============================================================================
' Always on and cheap (two Double reads per mark).  Prints an elapsed-time
' profile of the OK click so the slow step can be identified from the log
' instead of guessed at.  Lines are prefixed "PERF:" for easy filtering.
Private gPerfStart As Double
Private gPerfLast  As Double

' Date field placeholder text - change this to customize the placeholder hint
Private Const RDATE_PLACEHOLDER_TEXT As String = ""

' Guard flag for custom Staff ComboBox autocomplete (prevents re-entry in Change handlers)
Private gStaffAutoCompleting As Boolean

' Cached primary account sender name (e.g., extracted from "ABC (DEF)" → "DEF")
Private gSenderName As String

' API Lock, lock the form window to draft email window
Public Sub AttachToMailWindow()

    Dim formHWnd As LongPtr, mailHWnd As LongPtr
    
    formHWnd = FindWindow("ThunderDFrame", Me.Caption)
    mailHWnd = FindWindow("rctrl_renwnd32", Me.TargetMailCaption)
    
    If formHWnd <> 0 And mailHWnd <> 0 Then
        SetWindowLongPtr formHWnd, GWLP_HWNDPARENT, mailHWnd
    End If
End Sub

' Verbose trace — silent unless VERBOSE_LOGGING is True.  Section markers,
' results and errors use Debug.Print directly so they always appear.
Private Sub DebugLog(ByVal msg As String)
    If VERBOSE_LOGGING Then Debug.Print msg
End Sub

' Start a timing run.
Private Sub PerfBegin(ByVal what As String)
    gPerfStart = Timer
    gPerfLast = gPerfStart
    Debug.Print "PERF: ===== " & what & " ====="
End Sub

' Record the time since the previous mark, and since the start.
Private Sub PerfMark(ByVal label As String)
    Dim t As Double
    t = Timer
    ' Timer resets at midnight; guard so a rollover cannot print nonsense.
    If t < gPerfLast Then gPerfLast = t
    If t < gPerfStart Then gPerfStart = t
    Debug.Print "PERF: " & Format$((t - gPerfLast) * 1000, "0") & " ms" & _
                "   (total " & Format$((t - gPerfStart) * 1000, "0") & " ms)   " & label
    gPerfLast = t
End Sub

Private Function Nz(var As Variant, Optional default As Variant = "") As Variant
    If IsNull(var) Or IsError(var) Then
        Nz = default
    ElseIf VarType(var) = vbString Then
        If Trim(var) = "" Then
            Nz = default
        Else
            Nz = var
        End If
    Else
        Nz = var
    End If
End Function

Private Function CleanDateString(raw As Variant) As String
    Dim s As String
    
    ' 1. 防呆：任何 Null / Empty / Error 都變成空字串
    If IsNull(raw) Or IsError(raw) Then
        CleanDateString = ""
        Exit Function
    End If
    
    s = CStr(raw)                          ' 強制轉 String
    s = Trim(s)
    
    ' 2. 處理全形字元（中文輸入法最常見）
    s = Replace(s, "Ｒ", "R")               ' 全形 R
    s = Replace(s, "／", "/")               ' 全形斜線
    s = Replace(s, "：", ":")               ' 全形冒號（預防）
    s = Replace(s, "　", " ")               ' 全形空白
    
    ' 3. 移除開頭的 R 或 r（大小寫皆可）
    If Left(UCase(s), 1) = "R" Then
        s = Mid(s, 2)
    End If
    
    CleanDateString = Trim(s)
End Function

' Function to check if an email editing window is available
Public Function IsEmailEditingWindowAvailable() As Boolean
    Dim olInspector As Outlook.inspector
    Dim olExplorer As Outlook.Explorer
    Dim olSelection As Outlook.Selection
    'Dim activeWindowType As String

    On Error Resume Next
    IsEmailEditingWindowAvailable = False ' Default return value

    ' Determine which window is active
    'activeWindowType = TypeName(Application.ActiveWindow)
    'Debug.Print "IsEmailEditingWindowAvailable: Active window type: " & activeWindowType

    'Find the target email window and set it active on 20261005
    Dim foundReply As Boolean
    Dim ojbInspectors As Outlook.Inspectors
    
    Set ojbInspectors = Application.Inspectors
    foundReply = False
    
    ' Loop through each open window
    For Each objInspector In ojbInspectors
             
        ' Check if it is a reply email window by matching caption
        If objInspector.Caption = m_CurrentOwnerCaption Then
                
            ' Bring the target reply window to the front
            Set olInspector = objInspector
            Set Me.TargetMail = olInspector.CurrentItem
            'objInspector.Activite
                
            'MsgBox "Found and activated reply window: " & oItem.Subject, vbInformation
            foundReply = True
            Exit For ' Stop looping once the reply window is found
        End If
    Next objInspector
    
    'If Not foundReply Then
    '    MsgBox "No active reply email window was found.", vbExclamation
    'End If
    
    'End of Find the target email window and set it active on 20261005
    
    ' Handle Inspector mode (email editing window)
    'If activeWindowType = "Inspector" Then
    If foundReply = True Then
        ' Get the active inspector
        'Set olInspector = Application.ActiveInspector

        ' Check if there's an active inspector and it has a current item
        If olInspector Is Nothing Then
            Set TriggeringInspector = Nothing
            TriggeringWindowHandle = 0
            Exit Function
        End If

        If olInspector.CurrentItem Is Nothing Then
            Set TriggeringInspector = Nothing
            TriggeringWindowHandle = 0
            Exit Function
        End If

        ' Check if the current item is a mail item
        If olInspector.CurrentItem.Class = olMail Then
            ' Store the triggering inspector and window handle for later use
            Set TriggeringInspector = olInspector
            TriggeringWindowHandle = GetInspectorWindowHandle(olInspector)
            IsEmailEditingWindowAvailable = True
            Debug.Print "IsEmailEditingWindowAvailable: Inspector mode - Email item found"
        Else
            Set TriggeringInspector = Nothing
            TriggeringWindowHandle = 0
            Debug.Print "IsEmailEditingWindowAvailable: Inspector mode - Not a mail item"
        End If
    ' Handle Explorer mode (main Outlook window)
'    ElseIf activeWindowType = "Explorer" Then
'        Set olExplorer = Application.ActiveExplorer
'
'        If Not olExplorer Is Nothing Then
'            Set olSelection = olExplorer.Selection
'
'            If olSelection.count > 0 Then
'                Dim olItem As Object
'                Set olItem = olSelection.item(1)
'
'                If Not olItem Is Nothing And olItem.Class = olMail Then
'                    ' In Explorer mode, we can work with the selected email
'                    ' Store the triggering inspector if available
'                    On Error Resume Next
'                    Set TriggeringInspector = olItem.GetInspector
'                    On Error GoTo 0
'                    TriggeringWindowHandle = 0
'                    IsEmailEditingWindowAvailable = True
'                    Debug.Print "IsEmailEditingWindowAvailable: Explorer mode - Email item found"
'                Else
'                    Set TriggeringInspector = Nothing
'                    TriggeringWindowHandle = 0
'                    Debug.Print "IsEmailEditingWindowAvailable: Explorer mode - Not a mail item"
'                End If
'            Else
'                Set TriggeringInspector = Nothing
'                TriggeringWindowHandle = 0
'                Debug.Print "IsEmailEditingWindowAvailable: Explorer mode - No email selected"
'            End If
'        Else
'            Set TriggeringInspector = Nothing
'            TriggeringWindowHandle = 0
'            Debug.Print "IsEmailEditingWindowAvailable: Explorer mode - No Explorer found"
'        End If
    Else
        Set TriggeringInspector = Nothing
        TriggeringWindowHandle = 0
        Debug.Print "IsEmailEditingWindowAvailable: Active window is neither Inspector nor Explorer"
    End If

    On Error GoTo 0
End Function

' Function to get the window handle of an Inspector
Private Function GetInspectorWindowHandle(inspector As Outlook.inspector) As LongPtr
    Dim windowTitle As String
    Dim hWnd As LongPtr

    On Error Resume Next

    ' Try to get the window title from the inspector
    If Not inspector Is Nothing And Not inspector.CurrentItem Is Nothing Then
        windowTitle = inspector.Caption
        If windowTitle <> "" Then
            ' Find the window by title
            hWnd = FindWindowByTitle(windowTitle)
            If hWnd <> 0 Then
                GetInspectorWindowHandle = hWnd
                Exit Function
            End If
        End If
    End If

    ' If we can't find by title, return 0
    GetInspectorWindowHandle = 0
    On Error GoTo 0
End Function

' Function to find a window by its title
Private Function FindWindowByTitle(windowTitle As String) As LongPtr
    Dim hWnd As LongPtr
    Dim currentProcessId As Long
    Dim windowProcessId As Long

    On Error Resume Next

    currentProcessId = GetCurrentProcessId()

    ' Try to find the window with the exact title in the current process
    hWnd = FindWindow(vbNullString, windowTitle)
    If hWnd <> 0 Then
        GetWindowThreadProcessId hWnd, windowProcessId
        If windowProcessId = currentProcessId Then
            FindWindowByTitle = hWnd
            Exit Function
        End If
    End If

    ' If exact match not found, return 0
    FindWindowByTitle = 0
    On Error GoTo 0
End Function

' Function to bring the triggering window to the front
Private Sub BringTriggeringWindowToFront()
    On Error Resume Next

    If TriggeringWindowHandle <> 0 Then
        Debug.Print "Bringing triggering window to front, handle: " & TriggeringWindowHandle

        ' Restore the window if it's minimized
        ShowWindow TriggeringWindowHandle, SW_RESTORE

        ' Bring the window to the top
        BringWindowToTop TriggeringWindowHandle

        ' Set it as the foreground window
        SetForegroundWindow TriggeringWindowHandle

        Debug.Print "Triggering window brought to front successfully"
    Else
        Debug.Print "No triggering window handle available"
    End If

    On Error GoTo 0
End Sub

' Function to position UserForm7 in front of the triggering window
Private Sub PositionUserFormInFront()
    On Error Resume Next

    ' Bring the triggering window to front first
    Call BringTriggeringWindowToFront

    ' Small delay to ensure the window is brought to front
    Dim startTime As Date
    startTime = Now
    Do While DateDiff("s", startTime, Now) < 1
        DoEvents
    Loop

    Debug.Print "UserForm7 positioned in front of triggering window"
    On Error GoTo 0
End Sub

' Public function to capture the triggering context and show the form
Public Sub ShowWithContext()
    Debug.Print "=== ShowWithContext STARTED ==="
    On Error GoTo ErrHandler

    ' Capture the current context (don't show error message here - let CommandButton1_Click handle it)
    Dim olInspector As Outlook.inspector
    'Set olInspector = Application.ActiveInspector
    
    'Find the target email window and set it active on 20261005
    'init some indicaters
    Me.m_foundReply = False
    Dim ojbInspectors As Outlook.Inspectors
    
    Set ojbInspectors = Application.Inspectors
    foundReply = False
    
    ' Loop through each open window
    For Each objInspector In ojbInspectors
             
        ' Check if it is a reply email window by matching caption
        If objInspector.Caption = m_CurrentOwnerCaption Then
                
            ' Bring the target reply window to the front
            Set olInspector = objInspector
            'objInspector.Activite
                
            'MsgBox "Found and activated reply window: " & oItem.Subject, vbInformation
            foundReply = True
            Exit For ' Stop looping once the reply window is found
        End If
    Next objInspector
    
    'If Not foundReply Then
    '    MsgBox "No active reply email window was found.", vbExclamation
    'End If
    
    'End of Find the target email window and set it active on 20261005
    
    'If Not olInspector Is Nothing Then
    If foundReply = True Then
        ' Check if it's a mail item
        If olInspector.CurrentItem.Class = olMail Then
            Set TriggeringInspector = olInspector
            TriggeringWindowHandle = GetInspectorWindowHandle(olInspector)
            Debug.Print "ShowWithContext: Captured triggering inspector: " & olInspector.Caption
            Debug.Print "ShowWithContext: Window handle: " & TriggeringWindowHandle
        Else
            Set TriggeringInspector = Nothing
            TriggeringWindowHandle = 0
            Debug.Print "ShowWithContext: Current item is not a mail item"
        End If
    Else
        Set TriggeringInspector = Nothing
        TriggeringWindowHandle = 0
        Debug.Print "ShowWithContext: No active inspector found"
    End If

    ' Show the form (validation will happen when user clicks the button)
    Me.Show vbModeless
    Debug.Print "ShowWithContext: Form shown successfully"

    Exit Sub

ErrHandler:
    Debug.Print "ShowWithContext: Error occurred: " & Err.Description
    MsgBox "Error opening reminder form: " & Err.Description, vbCritical, "Error"
End Sub

Private Sub CommandButton1_BeforeDragOver(ByVal Cancel As MSForms.ReturnBoolean, ByVal Data As MSForms.DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As MSForms.fmDragState, ByVal Effect As MSForms.ReturnEffect, ByVal Shift As Integer)

End Sub

Private Sub CommandButton1_BeforeDropOrPaste(ByVal Cancel As MSForms.ReturnBoolean, ByVal Action As MSForms.fmAction, ByVal Data As MSForms.DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As MSForms.ReturnEffect, ByVal Shift As Integer)

End Sub

Private Sub Label1_Click()

End Sub

Private Sub UserForm_Initialize()
    
    Debug.Print "=== UserForm7_Initialize TRIGGERED ==="
    ' Build stamp: proves WHICH code is actually running.  A test log without this
    ' line means the machine is on an older build and the test proves nothing.
    Debug.Print "Userform7 build: 2026-08-06 two-tier staff autocomplete"

    'found email default value = false
    foundReply = False
    
    FormOpenYear = Year(Date)
    Debug.Print "FormOpenYear: " & FormOpenYear

    ' Initialize the triggering context variables
    Set TriggeringInspector = Nothing
    TriggeringWindowHandle = 0

    ' Initialize RemarkPrefix combo boxes
    Call InitializeRemarkPrefixComboBoxes

    ' Initialize Staff ComboBoxes with history and autocomplete settings
    Call InitializeStaffComboBoxes

    ' Leave Rdate_1 empty by default; user must enter a date explicitly.
    ' (Previously this auto-filled today's date, which was confusing.)
    Debug.Print "UserForm7_Activate: Rdate_1 left empty (default); existing value = '" & Rdate_1.Text & "'"
    ' Don't clear other Rdate fields - preserve any existing dates

    ' Update form header and column label text
    'Org update form header text before 20261005
    'Me.Caption = "Reminder"
    'End of Org update form header text before 20261005
    
    'Update form header text
    Me.Caption = "Reminder (" & m_CurrentOwnerCaption & ")"
    
    
    Dim uiCtrl As Control
    For Each uiCtrl In Me.Controls
        If TypeName(uiCtrl) = "Label" Then
            If uiCtrl.Caption = "Please luput Month/Day AND Remark" Then
                uiCtrl.Caption = "Reminder"
            End If
        End If
    Next uiCtrl

    ' Cache sender name for use as default attentive person when Staff field is left blank
    gSenderName = GetPrimaryAccountSenderName()

    ' Set placeholders for date input fields
    Call SetRdatePlaceholders

    Staff_1.Text = ""      'Attention Person
    Staff_2.Text = ""      'Attention Person
    Staff_3.Text = ""      'Attention Person
    Staff_4.Text = ""      'Attention Person
    Staff_5.Text = ""      'Attention Person
    Staff_6.Text = ""      'Attention Person
    Staff_7.Text = ""      'Attention Person
    Staff_8.Text = ""      'Attention Person
    Staff_9.Text = ""      'Attention Person
    Staff_10.Text = ""      'Attention Person
    Remark_1.Text = ""      'Remark
    Remark_2.Text = ""      'Remark
    Remark_3.Text = ""      'Remark
    Remark_4.Text = ""      'Remark
    Remark_5.Text = ""      'Remark
    Remark_6.Text = ""      'Remark
    Remark_7.Text = ""      'Remark
    Remark_8.Text = ""      'Remark
    Remark_9.Text = ""      'Remark
    Remark_10.Text = ""      'Remark

    ' Pre-populate rows from any existing TIXI lines in the current email draft
    Call ReadTIXIEntriesFromEmail

    ' Manage window positioning - bring triggering window to front and position this form appropriately
    Call PositionUserFormInFront

    Debug.Print "=== UserForm7_Initialize END ==="
End Sub

Private Sub UserForm_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Debug.Print "=== UserForm7_QueryClose TRIGGERED ==="
    ' Clean up window references when form is closed
    Set TriggeringInspector = Nothing
    TriggeringWindowHandle = 0
    Debug.Print "UserForm7_QueryClose: Cleaned up window references"
    
    'Start to add global lock on 20261005
    client.ReleaseGlobalLock
    'end to add global lock on 20261005
End Sub

' Read existing TIXI lines from the current email draft and pre-populate form rows.
' True when lines(idx) begins Outlook's quoted history.
'
' The form must only read TIXI lines from the LATEST reply.  The old code stopped
' only at a "-----" separator, which modern Outlook HTML replies never produce —
' they use a border-top divider that renders in plain text as a bare
' From:/Sent:/To:/Subject: header block.  A real thread had 57 such blocks and no
' dashed line at all, so the scan ran to the end of the message and filled every
' row from previous cycles.
'
' A lone "From:" is not enough — someone may quote that word in ordinary prose —
' so a second header line must follow within the next few lines.
Private Function IsQuotedHistoryStart(ByRef lines() As String, ByVal idx As Integer) As Boolean
    IsQuotedHistoryStart = False

    Dim l As String
    l = Trim(lines(idx))
    If l = "" Then Exit Function

    ' Classic separators (still emitted by some clients / plain-text replies)
    If Left(l, 5) = "-----" Then IsQuotedHistoryStart = True: Exit Function
    If Left(l, 5) = "_____" Then IsQuotedHistoryStart = True: Exit Function

    ' Outlook header block — English or localised.  Both are possible on these
    ' machines: the mailbox shows Chinese folder names while many threads carry
    ' English headers from external senders, so every variant is accepted.
    Dim ll As String
    ll = LCase(l)

    Dim isFrom As Boolean
    isFrom = (Left(ll, 5) = "from:") Or (Left(l, 4) = "寄件者") Or (Left(l, 4) = "發件人") _
             Or (Left(l, 4) = "?件人") Or (Left(l, 4) = "寄件人")
    If Not isFrom Then Exit Function

    ' Same line — Outlook's <br>-joined header can arrive as one line
    If InStr(ll, "sent:") > 1 Or InStr(ll, "subject:") > 1 Or InStr(ll, " to:") > 1 _
       Or InStr(l, "寄件日期") > 1 Or InStr(l, "收件者") > 1 Or InStr(l, "主旨") > 1 _
       Or InStr(l, "收件人") > 1 Or InStr(l, "主?") > 1 Then
        IsQuotedHistoryStart = True
        Exit Function
    End If

    ' Following lines — the usual plain-text layout
    Dim j As Integer
    Dim n As String
    Dim nr As String
    For j = idx + 1 To idx + 4
        If j > UBound(lines) Then Exit For
        nr = Trim(lines(j))
        n = LCase(nr)
        If Left(n, 5) = "sent:" Or Left(n, 3) = "to:" Or Left(n, 8) = "subject:" _
           Or Left(nr, 4) = "寄件日期" Or Left(nr, 3) = "收件者" Or Left(nr, 3) = "收件人" Then
            IsQuotedHistoryStart = True
            Exit Function
        End If
    Next j
End Function

' Return the leading R-date token of a TIXI line, or "" when the line does not
' start with a valid one.
'
' Guards against two things seen in real threads:
'   "TIXI Done"                  -> no date at all, must not create a row
'   "TIXI R7/31 for Carson"      -> legacy pipe-less format; without this the
'                                   whole string was written into the date box
'                                   because Split(.., "|") returned one element.
'
' Accepts  M/D  and  M/D/YY(YY), with or without a leading "R".
' restOut returns everything after the date token, so the legacy pipe-less format
' can be split further by SplitLegacyRemainder.
Private Function TixiDateToken(ByVal tixiContent As String, Optional ByRef restOut As String) As String
    TixiDateToken = ""
    restOut = ""

    Dim s As String
    s = Trim(tixiContent)
    If s = "" Then Exit Function

    ' First token, delimited by a space or a pipe — whichever comes first
    Dim cut As Integer, sp As Integer, pp As Integer
    sp = InStr(s, " ")
    pp = InStr(s, "|")
    If sp = 0 Then
        cut = pp
    ElseIf pp = 0 Then
        cut = sp
    ElseIf pp < sp Then
        cut = pp
    Else
        cut = sp
    End If

    Dim tok As String
    If cut > 0 Then
        tok = Trim(Left(s, cut - 1))
        restOut = Trim(Mid(s, cut))
    Else
        tok = s
        restOut = ""
    End If

    ' Strip a leading R / r
    If UCase(Left(tok, 1)) = "R" Then tok = Mid(tok, 2)
    If tok = "" Then Exit Function

    ' Must be 2 or 3 numeric parts separated by "/"
    Dim p() As String
    p = Split(tok, "/")
    If UBound(p) < 1 Or UBound(p) > 2 Then Exit Function

    Dim k As Integer
    For k = 0 To UBound(p)
        If Trim(p(k)) = "" Then Exit Function
        If Not IsNumeric(p(k)) Then Exit Function
    Next k

    ' Sanity-check month and day so "99/99" is rejected
    If CLng(p(0)) < 1 Or CLng(p(0)) > 12 Then Exit Function
    If CLng(p(1)) < 1 Or CLng(p(1)) > 31 Then Exit Function

    TixiDateToken = tok
End Function

' Legacy pipe-less TIXI lines carry a name or a free-text note directly after the
' date, with no separators at all:
'     R7/31 for Carson            -> staff  "Carson"
'     R7/3  Gather all feedback   -> remark "Gather all feedback"
'
' A leading "for" is dropped, then a SHORT remainder (one or two words) is taken
' as a staff name and anything longer as a remark.  This is a heuristic covering
' the two shapes that occur in practice; anything ambiguous goes to the remark
' rather than inventing a staff name.  Lines using the modern
' "date | staff | remark" form never reach here.
Private Sub SplitLegacyRemainder(ByVal rest As String, ByRef staffOut As String, ByRef remarkOut As String)
    staffOut = ""
    remarkOut = ""

    rest = Trim(rest)
    If rest = "" Then Exit Sub

    ' Drop a leading "for "
    If LCase(Left(rest, 4)) = "for " Then rest = Trim(Mid(rest, 5))
    If rest = "" Then Exit Sub

    ' Count words
    Dim w() As String
    w = Split(rest, " ")
    Dim n As Long, cnt As Long
    cnt = 0
    For n = LBound(w) To UBound(w)
        If Trim(w(n)) <> "" Then cnt = cnt + 1
    Next n

    If cnt <= 2 Then
        staffOut = rest
    Else
        remarkOut = rest
    End If
End Sub

Private Sub ReadTIXIEntriesFromEmail()
    Dim bodyText         As String
    Dim olInspector      As Outlook.inspector
    'Dim olExplorer       As Outlook.Explorer
    Dim olItem           As Object
    'Dim activeWindowType As String
    Dim lines()          As String
    Dim i                As Integer
    Dim rowNum           As Integer
    Dim line             As String
    Dim tixiContent      As String
    Dim parts()          As String
    Dim dateStr          As String
    Dim staffStr         As String
    Dim remarkStr        As String
    Dim remarkClean      As String
    Dim prefixDisplay    As String
    Dim availPfx()       As String
    Dim p                As Integer

    On Error Resume Next
    bodyText = ""
    'activeWindowType = TypeName(Application.ActiveWindow)

    'Find the target email window and set it active on 20261005
    Dim foundReply As Boolean
    Dim ojbInspectors As Outlook.Inspectors

    Set ojbInspectors = Application.Inspectors
    foundReply = False

    ' Loop through each open window
    For Each objInspector In ojbInspectors

        ' Check if it is a reply email window by matching caption
        If objInspector.Caption = m_CurrentOwnerCaption Then

            ' Bring the target reply window to the front
            Set olInspector = objInspector
            'objInspector.Activite

            'MsgBox "Found and activated reply window: " & oItem.Subject, vbInformation
            foundReply = True
            Exit For ' Stop looping once the reply window is found
        End If
    Next objInspector
    
    'If Not foundReply Then
    '    MsgBox "No active reply email window was found.", vbExclamation
    'End If
    
    'End of Find the target email window and set it active on 20261005
    
    'If activeWindowType = "Inspector" Then
    If Me.m_foundReply = True Then
        Set olInspector = Application.ActiveInspector
        If Not Me.m_objtor Is Nothing Then
            If Not olInspector.CurrentItem Is Nothing Then
                If olInspector.CurrentItem.Class = olMail Then
                    bodyText = olInspector.CurrentItem.body
                End If
            End If
        End If
'    ElseIf activeWindowType = "Explorer" Then
'        Set olExplorer = Application.ActiveExplorer
'        If Not olExplorer Is Nothing Then
'            Set olItem = olExplorer.ActiveInlineResponse
'            If olItem Is Nothing Then
'                If olExplorer.Selection.count > 0 Then
'                    Set olItem = olExplorer.Selection.item(1)
'                End If
'            End If
'            If Not olItem Is Nothing Then
'                If olItem.Class = olMail Then
'                    bodyText = olItem.body
'                End If
'            End If
'        End If
    End If
    On Error GoTo 0

    If Trim(bodyText) = "" Then
        Debug.Print "ReadTIXIEntriesFromEmail: no body found"
        Exit Sub
    End If

    ' Normalise line endings
    bodyText = Replace(bodyText, vbCr & vbLf, vbLf)
    bodyText = Replace(bodyText, vbCr, vbLf)
    lines = Split(bodyText, vbLf)

    availPfx = Split(AVAILABLE_PREFIXES, PREFIX_SEPARATOR)

    rowNum = 1
    For i = 0 To UBound(lines)
        If rowNum > 10 Then Exit For

        line = Trim(lines(i))

        ' Stop as soon as the quoted history begins — only the LATEST reply's
        ' TIXI lines belong in the form.
        If IsQuotedHistoryStart(lines, i) Then
            Debug.Print "ReadTIXIEntriesFromEmail: quoted history starts at line " & (i + 1) & " — stopping"
            Exit For
        End If

        If UCase(Left(line, 5)) = "TIXI " Then
            tixiContent = Trim(Mid(line, 6))      ' strip "TIXI "
            parts = Split(tixiContent, "|")

            ' Date: take only the leading R-date TOKEN, never the whole line.
            ' A line with no valid date ("TIXI Done") is skipped entirely.
            Dim tixiRest As String
            dateStr = TixiDateToken(tixiContent, tixiRest)
            If dateStr = "" Then
                Debug.Print "ReadTIXIEntriesFromEmail: skipping line without a valid TIXI date: " & line
                GoTo NextScanLine
            End If
            dateStr = NormalizeTIXIDate(dateStr)

            If dateStr <> "" Then
                staffStr = ""
                remarkStr = ""
                If UBound(parts) >= 1 Then
                    ' Modern format: date | staff | remark
                    staffStr = Trim(parts(1))
                    If UBound(parts) >= 2 Then remarkStr = Trim(parts(2))
                Else
                    ' Legacy pipe-less format — everything after the date token
                    Call SplitLegacyRemainder(tixiRest, staffStr, remarkStr)
                End If

                ' Detect known prefix code in remark; split it off for the combo box
                remarkClean = remarkStr
                prefixDisplay = ""
                For p = 0 To UBound(availPfx)
                    If Left(remarkStr, Len(availPfx(p))) = availPfx(p) Then
                        remarkClean = Trim(Mid(remarkStr, Len(availPfx(p)) + 1))
                        Select Case availPfx(p)
                            Case "QT-":    prefixDisplay = "Quote"
                            Case "RECAP-": prefixDisplay = "Recap"
                        End Select
                        Exit For
                    End If
                Next p

                On Error Resume Next
                Me.Controls("Rdate_" & rowNum).Text = dateStr
                Me.Controls("Rdate_" & rowNum).ForeColor = RGB(0, 0, 0)
                Me.Controls("Staff_" & rowNum).Text = staffStr
                ' Set remark body first (no prefix), then set combo — the combo Change
                ' event calls UpdateRemarkWithPrefix which re-applies the prefix cleanly.
                Me.Controls("Remark_" & rowNum).Text = remarkClean
                If prefixDisplay <> "" Then
                    Me.Controls("RemarkPrefix_" & rowNum).Value = prefixDisplay
                End If
                On Error GoTo 0

                Debug.Print "ReadTIXIEntriesFromEmail: row " & rowNum & " -> " & dateStr & " | " & staffStr & " | " & prefixDisplay & " | " & remarkClean
                rowNum = rowNum + 1
            End If
        End If
NextScanLine:
    Next i

    Debug.Print "ReadTIXIEntriesFromEmail: loaded " & (rowNum - 1) & " entries"
End Sub

' Normalise a date string from a TIXI line (M/D or M/D/YYYY) → MM/DD/YYYY.
' Uses the current year when no year is present in the source string.
Private Function NormalizeTIXIDate(rawDate As String) As String
    Dim cleaned As String
    Dim parts() As String
    Dim m As Long, d As Long, Y As Long

    cleaned = Trim(rawDate)
    If cleaned = "" Then NormalizeTIXIDate = "": Exit Function
    If InStr(cleaned, "/") = 0 Then NormalizeTIXIDate = cleaned: Exit Function

    m = 0: d = 0: Y = 0
    On Error Resume Next
    parts = Split(cleaned, "/")
    If UBound(parts) >= 1 Then
        m = CLng(Trim(parts(0)))
        d = CLng(Trim(parts(1)))
    End If
    If UBound(parts) >= 2 Then
        Y = CLng(Trim(parts(2)))
        If Y > 0 And Y < 100 Then Y = Y + 2000
    End If
    On Error GoTo 0

    If Y = 0 Then Y = Year(Date)
    If m >= 1 And m <= 12 And d >= 1 And d <= 31 Then
        NormalizeTIXIDate = Format(m, "00") & "/" & Format(d, "00") & "/" & CStr(Y)
    Else
        NormalizeTIXIDate = cleaned
    End If
End Function

' Scan the new-message section (everything before the "-----" thread separator) and
' delete every TIXI line found there, plus the blank separator AppendAllEntries adds.
' TIXI lines are not always at line 1 (blank lines may precede them), so we scan the
' whole section, collect indices, then delete from highest to lowest to avoid index shift.
' Decide whether paragraph text `t` (already extracted, plus the few that follow
' it) begins the quoted history.  Takes plain strings so the caller can supply
' text it has already read — no COM access here at all.
'
' CRITICAL DETAIL: Outlook builds its reply header with <br> between the fields,
' not <p> or <div>.  Word renders <br> as a LINE break (Chr 11), not a paragraph
' mark, so the whole block arrives as ONE paragraph:
'     "From: Carson <...>|Sent: Mon...|To: ...|Subject: ..."
' An earlier version only looked at the FOLLOWING paragraphs for "Sent:", found
' the body text instead, and never recognised the boundary — so the clear pass
' walked the entire thread and deleted TIXI lines out of every earlier reply.
' Both layouts are handled: same-paragraph first, then the lookahead.
Private Function IsQuotedHistoryText(ByVal t As String, ByRef paras() As String, _
                                     ByVal idx As Long, ByVal lastIdx As Long) As Boolean
    IsQuotedHistoryText = False

    t = Trim(t)
    If t = "" Then Exit Function

    If Left(t, 5) = "-----" Then IsQuotedHistoryText = True: Exit Function
    If Left(t, 5) = "_____" Then IsQuotedHistoryText = True: Exit Function

    Dim lt As String
    lt = LCase(t)

    ' Header block, English or localised (Traditional / Simplified Chinese)
    Dim isFrom As Boolean
    isFrom = (Left(lt, 5) = "from:") Or (Left(t, 4) = "寄件者") Or (Left(t, 4) = "?件人") _
             Or (Left(t, 4) = "寄件人") Or (Left(t, 4) = "發件人")
    If Not isFrom Then Exit Function

    ' (a) Same paragraph — the <br> case.  Look past the first line for a second
    '     header field.
    If InStr(lt, "sent:") > 1 Or InStr(lt, "subject:") > 1 Or InStr(lt, " to:") > 1 _
       Or InStr(t, "寄件日期") > 1 Or InStr(t, "收件者") > 1 Or InStr(t, "主旨") > 1 _
       Or InStr(t, "收件人") > 1 Or InStr(t, "主?") > 1 Then
        IsQuotedHistoryText = True
        Exit Function
    End If

    ' (b) Separate paragraphs — the plain-text / <p> case.
    Dim j As Long
    Dim n As String
    For j = idx + 1 To idx + 4
        If j > lastIdx Then Exit For
        n = LCase(Trim(paras(j)))
        If Left(n, 5) = "sent:" Or Left(n, 3) = "to:" Or Left(n, 8) = "subject:" _
           Or Left(Trim(paras(j)), 4) = "寄件日期" Or Left(Trim(paras(j)), 3) = "收件者" _
           Or Left(Trim(paras(j)), 3) = "收件人" Then
            IsQuotedHistoryText = True
            Exit Function
        End If
    Next j
End Function

Private Sub ClearTIXILinesFromEmail()
    Dim wordDoc          As Object
    Dim olInspector      As Outlook.inspector
    Dim olExplorer       As Outlook.Explorer
    Dim olItem           As Object
    Dim olInline         As Object
    Dim inlineInsp       As Outlook.inspector
    Dim selInsp          As Outlook.inspector
    'Dim activeWindowType As String
    Dim paraText         As String
    Dim paraClean        As String
    Dim i                As Integer
    Dim j                As Integer
    Dim tixiIndices(49)  As Integer   ' up to 50 TIXI + 1 blank separator
    Dim tixiCount        As Integer

    On Error Resume Next
    'activeWindowType = TypeName(Application.ActiveWindow)
    
    'Find the target email window and set it active on 20261005
    Dim foundReply As Boolean
    Dim ojbInspectors As Outlook.Inspectors
    
    Set ojbInspectors = Application.Inspectors
    foundReply = False
    
    ' Loop through each open window
    For Each objInspector In ojbInspectors
             
        ' Check if it is a reply email window by matching caption
        If objInspector.Caption = m_CurrentOwnerCaption Then
                
            ' Bring the target reply window to the front
            Set olInspector = objInspector
            'objInspector.Activite
                
            'MsgBox "Found and activated reply window: " & oItem.Subject, vbInformation
            foundReply = True
            Exit For ' Stop looping once the reply window is found
        End If
    Next objInspector
    
    'If Not foundReply Then
    '    MsgBox "No active reply email window was found.", vbExclamation
    'End If
    
    'End of Find the target email window and set it active on 20261005
    
    'If activeWindowType = "Inspector" Then
    If foundReply = True Then
        'Set olInspector = Application.ActiveInspector
        If Not olInspector Is Nothing Then
            If olInspector.IsWordMail And olInspector.EditorType = olEditorWord Then
                Set wordDoc = olInspector.WordEditor
            End If
        End If
'    ElseIf activeWindowType = "Explorer" Then
'        Set olExplorer = Application.ActiveExplorer
'        If Not olExplorer Is Nothing Then
'            Set olInline = olExplorer.ActiveInlineResponse
'            If Not olInline Is Nothing Then
'                ' INLINE (reading-pane) REPLY — must target the VISIBLE editor.
'                '
'                ' olInline.GetInspector returns a separate, hidden inspector whose
'                ' .WordEditor is a DIFFERENT Document instance from the one the
'                ' user is typing in.  Clearing there deleted nothing visible while
'                ' AddAllEntriesToCurrentEmail — which writes through
'                ' WordEditor.Application.Selection, i.e. the real inline editor —
'                ' then inserted on top of the old TIXI lines.  Symptom: old lines
'                ' never removed inline, but fine in a separate window.
'                '
'                ' Explorer.ActiveInlineResponseWordEditor is the documented handle
'                ' for the visible inline editor; the Selection.Document fallback
'                ' resolves to exactly what AddAllEntriesToCurrentEmail uses.
'                Set wordDoc = olExplorer.ActiveInlineResponseWordEditor
'                If Err.Number <> 0 Or wordDoc Is Nothing Then
'                    Err.Clear
'                    Set inlineInsp = olInline.GetInspector
'                    If Not inlineInsp Is Nothing Then
'                        If inlineInsp.IsWordMail And inlineInsp.EditorType = olEditorWord Then
'                            Set wordDoc = inlineInsp.WordEditor.Application.Selection.Document
'                            If Err.Number <> 0 Or wordDoc Is Nothing Then
'                                Err.Clear
'                                Set wordDoc = inlineInsp.WordEditor
'                            End If
'                        End If
'                    End If
'                    Debug.Print "ClearTIXILinesFromEmail: inline editor via fallback path"
'                Else
'                    Debug.Print "ClearTIXILinesFromEmail: inline editor via ActiveInlineResponseWordEditor"
'                End If
'            Else
'                If olExplorer.Selection.count > 0 Then
'                    Set olItem = olExplorer.Selection.item(1)
'                    If Not olItem Is Nothing Then
'                        Set selInsp = olItem.GetInspector
'                        If Not selInsp Is Nothing Then
'                            If selInsp.IsWordMail And selInsp.EditorType = olEditorWord Then
'                                Set wordDoc = selInsp.WordEditor
'                            End If
'                        End If
'                    End If
'                End If
'            End If
'        End If
    End If
    On Error GoTo 0

    If wordDoc Is Nothing Then
        Debug.Print "ClearTIXILinesFromEmail: no WordEditor found, skipping"
        Exit Sub
    End If

    ' Forward pass over the LATEST REPLY ONLY, collecting 1-based indices of every
    ' "TIXI ..." paragraph.
    '
    ' The quoted history must never be modified.  The old stop condition was a
    ' "-----" separator, which modern Outlook HTML replies do not produce — they
    ' use a border-top divider that appears as a From:/Sent:/To: header block.  So
    ' the scan ran to the end of the message and deleted TIXI lines out of every
    ' earlier reply in the thread, rewriting history the user had not touched.
    ' PERFORMANCE: read the whole body in ONE COM call and scan it in memory.
    ' Reading wordDoc.Paragraphs(i).Range.Text per paragraph is a COM round-trip
    ' each; on a long thread that measured 7172 ms — 94% of the entire OK click.
    ' Content.Text costs one call, and the scan below touches no COM at all.
    Dim docText As String
    Dim paras() As String
    Dim paraTotal As Long

    docText = wordDoc.Content.Text
    ' Word separates paragraphs with Chr(13).  Line breaks from <br> are Chr(11)
    ' and deliberately NOT split on — they belong to the same paragraph, which is
    ' exactly how Outlook's reply header arrives.
    paras = Split(docText, vbCr)
    paraTotal = UBound(paras)

    Debug.Print "ClearTIXILinesFromEmail: scanning " & (paraTotal + 1) & " paragraph(s) (1 COM read)"

    tixiCount = 0
    Dim boundaryIdx As Long
    boundaryIdx = -1

    For i = 1 To paraTotal + 1
        paraClean = paras(i - 1)          ' 0-based array, 1-based paragraph index

        If IsQuotedHistoryText(paraClean, paras, i - 1, paraTotal) Then
            boundaryIdx = i
            Debug.Print "ClearTIXILinesFromEmail: quoted history starts at paragraph " & i & " — stopping"
            Exit For
        End If

        If UCase(Left(Trim(paraClean), 5)) = "TIXI " Then
            If tixiCount <= UBound(tixiIndices) - 1 Then
                tixiIndices(tixiCount) = i
                tixiCount = tixiCount + 1
            End If
        End If
    Next i

    ' Also mark the blank separator line immediately after the last TIXI for deletion.
    ' (AddAllEntriesToCurrentEmail appends one vbCrLf after the TIXI block.)
    ' (also read from the in-memory array — still no COM)
    If tixiCount > 0 Then
        Dim lastIdx As Integer: lastIdx = tixiIndices(tixiCount - 1)
        If lastIdx <= paraTotal Then
            paraClean = paras(lastIdx)          ' paragraph lastIdx+1, 0-based
            If Trim(paraClean) = "" And Left(paraClean, 5) <> "-----" Then
                tixiIndices(tixiCount) = lastIdx + 1
                tixiCount = tixiCount + 1
            End If
        End If
    End If

    ' DIAGNOSTIC: if no boundary was found, show the first few paragraphs so the
    ' reason is visible in the log instead of having to guess at the markup.
    If boundaryIdx = -1 Then
        Debug.Print "ClearTIXILinesFromEmail: WARNING - no quoted-history boundary found;" & _
                    " only the paragraphs listed below were considered part of the live reply"
        Dim dbgI As Long
        For dbgI = 0 To 11
            If dbgI > paraTotal Then Exit For
            Debug.Print "   para " & (dbgI + 1) & ": " & Left(Replace(paras(dbgI), vbVerticalTab, "<BR>"), 90)
        Next dbgI
    End If

    ' Delete from highest index to lowest so earlier indices remain valid.
    ' These are the only COM calls in the whole routine.
    For j = tixiCount - 1 To 0 Step -1
        On Error Resume Next
        wordDoc.Paragraphs(tixiIndices(j)).Range.Delete
        On Error GoTo 0
    Next j

    Debug.Print "ClearTIXILinesFromEmail: cleared " & tixiCount & " paragraph(s) of " & _
                (paraTotal + 1) & " scanned" & _
                IIf(boundaryIdx > 0, " (live reply = paragraphs 1.." & (boundaryIdx - 1) & ")", "")
End Sub

' Initialize all RemarkPrefix combo boxes
Private Sub InitializeRemarkPrefixComboBoxes()
    Dim i As Integer
    Dim comboBoxName As String
    Dim comboBox As Control
    Dim prefixOptions As Variant
    Dim j As Integer

    ' Get available prefix options
    prefixOptions = GetPrefixOptions()

    For i = 1 To 10
        comboBoxName = "RemarkPrefix_" & i
        On Error Resume Next
        Set comboBox = Me.Controls(comboBoxName)
        If Not comboBox Is Nothing Then
            comboBox.Clear
            comboBox.AddItem ""        ' Empty default option

            ' Add all available prefix options
            For j = 0 To UBound(prefixOptions)
                comboBox.AddItem prefixOptions(j)
            Next j

            comboBox.ListIndex = 0     ' Set default to empty
        End If
        On Error GoTo 0
    Next i
End Sub

' Get available prefix options for combo boxes
Private Function GetPrefixOptions() As Variant
    Dim prefixes() As String
    Dim prefixList As String
    Dim i As Integer

    prefixList = AVAILABLE_PREFIXES
    prefixes = Split(prefixList, PREFIX_SEPARATOR)

    ' Convert prefix codes to display names
    For i = 0 To UBound(prefixes)
        Select Case prefixes(i)
            Case "QT-"
                prefixes(i) = "Quote"
            Case "RECAP-"
                prefixes(i) = "Recap"
            ' Add more cases here for future prefixes
        End Select
    Next i

    GetPrefixOptions = prefixes
End Function

' Event handlers for RemarkPrefix combo boxes
Private Sub RemarkPrefix_1_Change()
    Call UpdateRemarkWithPrefix(1)
End Sub

Private Sub RemarkPrefix_2_Change()
    Call UpdateRemarkWithPrefix(2)
End Sub

Private Sub RemarkPrefix_3_Change()
    Call UpdateRemarkWithPrefix(3)
End Sub

Private Sub RemarkPrefix_4_Change()
    Call UpdateRemarkWithPrefix(4)
End Sub

Private Sub RemarkPrefix_5_Change()
    Call UpdateRemarkWithPrefix(5)
End Sub

Private Sub RemarkPrefix_6_Change()
    Call UpdateRemarkWithPrefix(6)
End Sub

Private Sub RemarkPrefix_7_Change()
    Call UpdateRemarkWithPrefix(7)
End Sub

Private Sub RemarkPrefix_8_Change()
    Call UpdateRemarkWithPrefix(8)
End Sub

Private Sub RemarkPrefix_9_Change()
    Call UpdateRemarkWithPrefix(9)
End Sub

Private Sub RemarkPrefix_10_Change()
    Call UpdateRemarkWithPrefix(10)
End Sub

' Update Remark text box with appropriate prefix based on combo box selection
Private Sub UpdateRemarkWithPrefix(remarkNumber As Integer)
    On Error GoTo ErrHandler

    Dim prefixComboName As String
    Dim remarkTextBoxName As String
    Dim prefixCombo As Control
    Dim remarkTextBox As Control
    Dim selectedPrefix As String
    Dim currentText As String
    Dim cleanText As String
    Dim newText As String

    ' Build control names
    prefixComboName = "RemarkPrefix_" & remarkNumber
    remarkTextBoxName = "Remark_" & remarkNumber

    ' Get the controls
    Set prefixCombo = Me.Controls(prefixComboName)
    Set remarkTextBox = Me.Controls(remarkTextBoxName)

    ' Get current selection and text
    selectedPrefix = prefixCombo.Value
    currentText = remarkTextBox.Text

    Debug.Print "UpdateRemarkWithPrefix " & remarkNumber & ": Selected='" & selectedPrefix & "', Current text='" & currentText & "'"

    ' Remove ALL existing prefixes from the text using the prefix list
    cleanText = RemoveAllPrefixes(currentText)

    ' Apply new prefix based on selection
    newText = ApplyPrefix(selectedPrefix, cleanText)

    ' Update the text box
    remarkTextBox.Text = newText

    Debug.Print "UpdateRemarkWithPrefix " & remarkNumber & ": Clean text='" & cleanText & "', Final text='" & newText & "'"

    Exit Sub

ErrHandler:
    Debug.Print "Error in UpdateRemarkWithPrefix for Remark " & remarkNumber & ": " & Err.Description
End Sub

' Remove all known prefixes from text
Private Function RemoveAllPrefixes(inputText As String) As String
    Dim cleanText As String
    Dim prefixes() As String
    Dim foundPrefix As Boolean
    Dim i As Integer
    Dim currentPrefix As String
    Dim prefixLength As Integer

    cleanText = inputText
    prefixes = Split(AVAILABLE_PREFIXES, PREFIX_SEPARATOR)

    ' Sort prefixes by length (longest first) to avoid partial matches
    Call SortPrefixesByLength(prefixes)

    ' Keep removing prefixes until none are found
    Do
        foundPrefix = False

        ' Check each known prefix (sorted by length descending to avoid partial matches)
        For i = 0 To UBound(prefixes)
            currentPrefix = prefixes(i)
            prefixLength = Len(currentPrefix)

            If Left(cleanText, prefixLength) = currentPrefix Then
                cleanText = Mid(cleanText, prefixLength + 1)
                foundPrefix = True
                Debug.Print "Removed prefix: " & currentPrefix & ", Remaining text: " & cleanText
                Exit For ' Start over to check for more prefixes
            End If
        Next i
    Loop While foundPrefix

    ' Trim any leading/trailing spaces after prefix removal
    RemoveAllPrefixes = Trim(cleanText)
End Function

' Apply the selected prefix to clean text
Private Function ApplyPrefix(selectedPrefix As String, cleanText As String) As String
    Dim newText As String

    Select Case selectedPrefix
        Case "Quote"
            newText = "QT-" & cleanText
        Case "Recap"
            newText = "RECAP-" & cleanText
        Case Else ' Empty or other selection (including blank)
            newText = cleanText
    End Select

    ApplyPrefix = newText
End Function

' Sort prefixes by length (longest first) to prevent partial matches
Private Sub SortPrefixesByLength(ByRef prefixes() As String)
    Dim i As Integer
    Dim j As Integer
    Dim temp As String

    ' Simple bubble sort by length (descending)
    For i = 0 To UBound(prefixes) - 1
        For j = i + 1 To UBound(prefixes)
            If Len(prefixes(i)) < Len(prefixes(j)) Then
                temp = prefixes(i)
                prefixes(i) = prefixes(j)
                prefixes(j) = temp
            End If
        Next j
    Next i
End Sub

' ============================================================================
' STAFF HISTORY AND AUTOCOMPLETE FUNCTIONS
' ============================================================================
' Max 20 most recent names, auto-sorted with most recent first

' Load staff history from the registry.
'
' The list is stored as ONE tab-delimited value.  It used to be 20 separate keys,
' which meant every save performed ~20 reads plus ~20 writes — and because the OK
' handler saved each name twice, a two-row form issued roughly 160 registry
' operations and took seconds.  One value makes it one read and one write.
'
' Legacy data is migrated transparently: if the single value is absent the old
' per-index keys are read once, rewritten in the new format, and the old keys are
' cleared.  Without this, everyone would lose their saved names on upgrade.
Private Function LoadStaffHistory() As Variant
    Dim raw As String
    Dim i As Integer
    Dim count As Integer
    Dim staffName As String
    Dim historyArray() As String

    On Error Resume Next

    ' --- Preferred: the single packed value ---
    raw = GetSetting(STAFF_HISTORY_SECTION, "StaffHistory", STAFF_HISTORY_LIST_KEY, "")
    If raw <> "" Then
        Dim packed() As String
        packed = Split(raw, vbTab)
        count = 0
        For i = LBound(packed) To UBound(packed)
            If Trim(packed(i)) <> "" Then
                ReDim Preserve historyArray(count)
                historyArray(count) = Trim(packed(i))
                count = count + 1
                If count >= STAFF_HISTORY_MAX_COUNT Then Exit For
            End If
        Next i
        On Error GoTo 0
        If count > 0 Then LoadStaffHistory = historyArray Else LoadStaffHistory = Array()
        Exit Function
    End If

    ' --- Migration: read the legacy per-index keys once ---
    count = 0
    For i = 1 To STAFF_HISTORY_MAX_COUNT
        staffName = GetSetting(STAFF_HISTORY_SECTION, "StaffHistory", STAFF_HISTORY_KEY_PREFIX & i, "")
        If staffName <> "" Then
            ReDim Preserve historyArray(count)
            historyArray(count) = staffName
            count = count + 1
        End If
    Next i

    If count > 0 Then
        ' Rewrite in the new format and retire the old keys
        SaveSetting STAFF_HISTORY_SECTION, "StaffHistory", STAFF_HISTORY_LIST_KEY, Join(historyArray, vbTab)
        For i = 1 To STAFF_HISTORY_MAX_COUNT
            DeleteSetting STAFF_HISTORY_SECTION, "StaffHistory", STAFF_HISTORY_KEY_PREFIX & i
            Err.Clear
        Next i
        Debug.Print "LoadStaffHistory: migrated " & count & " name(s) from the legacy per-key format"
    End If

    On Error GoTo 0

    If count > 0 Then
        LoadStaffHistory = historyArray
    Else
        LoadStaffHistory = Array()
    End If
End Function

' Save a staff name to history, maintaining order (most recent first) and removing duplicates
Private Sub SaveStaffToHistory(staffName As String)
    Dim historyArray As Variant
    Dim newArray() As String
    Dim i As Integer
    Dim count As Integer
    Dim found As Boolean

    On Error Resume Next

    staffName = Trim(staffName)
    If staffName = "" Then
        On Error GoTo 0
        Exit Sub
    End If

    ' Load current history
    historyArray = LoadStaffHistory()

    ' Check if name already exists and remove it
    found = False
    count = 0

    If UBound(historyArray) >= 0 Then
        For i = 0 To UBound(historyArray)
            If historyArray(i) <> staffName Then
                ReDim Preserve newArray(count)
                newArray(count) = historyArray(i)
                count = count + 1
            Else
                found = True
            End If
        Next i
    End If

    ' Shift existing entries and add new one at the beginning
    ' Build final array: [new name] + [up to 19 existing names]
    Dim finalArray() As String
    ReDim finalArray(0)
    finalArray(0) = staffName

    ' Add up to 19 more entries from newArray
    If count > 0 Then
        Dim maxToAdd As Integer
        maxToAdd = IIf(count - 1 < STAFF_HISTORY_MAX_COUNT - 2, count - 1, STAFF_HISTORY_MAX_COUNT - 2)
        For i = 0 To maxToAdd
            ReDim Preserve finalArray(i + 1)
            finalArray(i + 1) = newArray(i)
        Next i
    End If

    ' Save to registry — ONE write for the whole list.
    ' There is no trailing-entry cleanup to do: the single value always holds the
    ' complete list, so shorter lists simply overwrite longer ones.
    SaveSetting STAFF_HISTORY_SECTION, "StaffHistory", STAFF_HISTORY_LIST_KEY, Join(finalArray, vbTab)

    On Error GoTo 0
    DebugLog "SaveStaffToHistory: '" & staffName & "' -> position 1 (" & (UBound(finalArray) + 1) & " names stored)"
End Sub

' Remove ONE exact-case entry from the saved staff history (Shift+Delete in a
' Staff dropdown).  Exact-case because casing variants ('test' / 'Test') are
' deliberately kept as separate entries - removing one must not touch the other.
' Effect is per-PC: the history lives in HKCU, same as the rest of the feature.
Private Sub RemoveStaffFromHistory(ByVal staffName As String)
    Dim historyArray As Variant
    Dim keep() As String
    Dim i As Integer
    Dim count As Integer

    On Error Resume Next

    historyArray = LoadStaffHistory()
    count = 0

    If UBound(historyArray) >= 0 Then
        For i = 0 To UBound(historyArray)
            If StrComp(CStr(historyArray(i)), staffName, vbBinaryCompare) <> 0 Then
                ReDim Preserve keep(count)
                keep(count) = CStr(historyArray(i))
                count = count + 1
            End If
        Next i
    End If

    If count > 0 Then
        SaveSetting STAFF_HISTORY_SECTION, "StaffHistory", STAFF_HISTORY_LIST_KEY, Join(keep, vbTab)
    Else
        SaveSetting STAFF_HISTORY_SECTION, "StaffHistory", STAFF_HISTORY_LIST_KEY, ""
    End If

    ' Always-on log line (not DebugLog): removals are rare and worth a record.
    Debug.Print "StaffHistory: removed '" & staffName & "' (" & count & " name(s) remain)"
    On Error GoTo 0
End Sub

' Reload the dropdown lists of all 10 Staff boxes from the registry after a
' removal.  Each box KEEPS whatever text is currently in it - only the lists
' change - except the box the removal came from, which is cleared because the
' control had already replaced its text with the (now removed) list row.
'
' The text is restored via SelText, never by assigning .Text: a .Text assignment
' runs the control's case-insensitive list lookup and snaps to the first
' matching row's casing (the bug fixed on 2026-08-06).
Private Sub RefreshStaffHistoryLists(ByVal clearBoxName As String)
    Dim historyArray As Variant
    Dim i As Integer
    Dim j As Integer
    Dim cb As Control
    Dim keepText As String

    On Error Resume Next

    historyArray = LoadStaffHistory()
    gStaffAutoCompleting = True

    For i = 1 To 10
        Set cb = Me.Controls("Staff_" & i)
        If Not cb Is Nothing Then
            If cb.Name = clearBoxName Then
                keepText = ""
            Else
                keepText = cb.Text
            End If

            cb.Clear
            If UBound(historyArray) >= 0 Then
                For j = 0 To UBound(historyArray)
                    cb.AddItem historyArray(j)
                Next j
            End If

            cb.SelStart = 0
            cb.SelLength = Len(cb.Text)
            cb.SelText = keepText
        End If
    Next i

    gStaffAutoCompleting = False
    On Error GoTo 0
End Sub

' Extract the sender's short name from the primary Outlook account.
' Account.DisplayName for these IMAP/non-Exchange stores IS the email address,
' so we probe multiple sources in order until we find one in "ABC (DEF)" format.
' Debug output logs every candidate so the right source can be confirmed.
Private Function GetPrimaryAccountSenderName() As String
    On Error Resume Next
    Dim olNs As Outlook.NameSpace
    Set olNs = Application.GetNamespace("MAPI")

    ' Log all candidates for diagnosis
    Dim i As Integer
    For i = 1 To olNs.Accounts.count
        Debug.Print "Account " & i & ":"
        Debug.Print "  .DisplayName = '" & olNs.Accounts(i).displayName & "'"
        Debug.Print "  .UserName    = '" & olNs.Accounts(i).username & "'"
        Debug.Print "  .SmtpAddress = '" & olNs.Accounts(i).SmtpAddress & "'"
    Next i
    Dim cuName As String
    cuName = olNs.CurrentUser.Name
    Debug.Print "Session.CurrentUser.Name = '" & cuName & "'"
    On Error GoTo 0

    ' Pick the first source that is a real name (not an email address).
    ' A bare email address (contains "@") is never a useful display name.
    ' If a value is in "ABC (DEF)" format the inner part is extracted later.
    ' Priority: CurrentUser.Name > Account.UserName > Account.DisplayName
    Dim displayName As String
    displayName = ""

    ' 1. Session.CurrentUser.Name — Exchange/MAPI GAL display name
    If cuName <> "" And InStr(cuName, "@") = 0 Then
        displayName = cuName
        Debug.Print "GetPrimaryAccountSenderName: using CurrentUser.Name"
    End If

    ' 2. Account.UserName — sometimes holds the friendly name for IMAP accounts
    If displayName = "" And olNs.Accounts.count >= 1 Then
        On Error Resume Next
        Dim un As String
        un = olNs.Accounts(1).username
        On Error GoTo 0
        Debug.Print "GetPrimaryAccountSenderName: Account(1).UserName = '" & un & "'"
        If un <> "" And InStr(un, "@") = 0 Then
            displayName = un
            Debug.Print "GetPrimaryAccountSenderName: using Account.UserName"
        End If
    End If

    ' 3. Account.DisplayName — last resort (usually the email address here)
    If displayName = "" And olNs.Accounts.count >= 1 Then
        On Error Resume Next
        displayName = olNs.Accounts(1).displayName
        On Error GoTo 0
        Debug.Print "GetPrimaryAccountSenderName: falling back to Account.DisplayName"
    End If

    ' Extract DEF from "ABC (DEF)"
    Dim openParen As Integer, closeParen As Integer
    openParen = InStr(displayName, "(")
    closeParen = InStr(displayName, ")")
    If openParen > 0 And closeParen > openParen Then
        GetPrimaryAccountSenderName = Trim(Mid(displayName, openParen + 1, closeParen - openParen - 1))
    ElseIf Len(Trim(displayName)) > 0 Then
        GetPrimaryAccountSenderName = Trim(displayName)
    Else
        GetPrimaryAccountSenderName = ""
    End If
    Debug.Print "GetPrimaryAccountSenderName: '" & displayName & "' -> '" & GetPrimaryAccountSenderName & "'"
End Function

' Custom inline autocomplete for Staff ComboBoxes (called from each Staff_N_Change).
' Finds the first history item whose prefix matches what the user has typed so far,
' appends the rest as a selected suggestion, and preserves the user's original casing.
Private Sub HandleStaffAutoComplete(cb As MSForms.comboBox)
    If gStaffAutoCompleting Then Exit Sub
    Dim typed As String
    ' Determine the user-typed portion: everything left of any active autocomplete selection
    If cb.SelLength > 0 And (cb.SelStart + cb.SelLength) = Len(cb.Text) Then
        typed = Left(cb.Text, cb.SelStart)
    Else
        typed = cb.Text
    End If
    If Len(typed) = 0 Then Exit Sub
    DebugLog "AutoComplete[" & cb.Name & "]: typed='" & typed & "'"

    ' TWO-TIER MATCHING.  History can hold casing variants of the same letters
    ' ("abc" and "Abc") as genuinely separate entries, so the user's casing must
    ' decide between them.
    '
    ' Pass 1 - exact-case prefix match: typing "A" picks "Abc" even when "abc"
    '          sits earlier in the list.
    ' Pass 2 - only when pass 1 found nothing, case-insensitive fallback: typing
    '          "A" when history holds only "abc" still gets a suggestion.  The
    '          suffix-append below keeps the typed characters exactly as typed,
    '          so the field shows "A" + "bc" - never a rewrite to "abc".
    Dim i As Integer
    Dim item As String
    Dim matched As String
    matched = ""

    For i = 0 To cb.ListCount - 1
        item = cb.List(i)
        If Len(item) >= Len(typed) And InStr(1, item, typed, vbBinaryCompare) = 1 Then
            matched = item
            DebugLog "AutoComplete[" & cb.Name & "]: TIER 1 exact-case match '" & matched & "' at index " & i
            Exit For
        End If
    Next i

    If matched = "" Then
        For i = 0 To cb.ListCount - 1
            item = cb.List(i)
            If Len(item) >= Len(typed) And InStr(1, item, typed, vbTextCompare) = 1 Then
                matched = item
                DebugLog "AutoComplete[" & cb.Name & "]: TIER 2 case-insensitive match '" & matched & "' at index " & i
                Exit For
            End If
        Next i
    End If

    If matched <> "" Then
        gStaffAutoCompleting = True
        ' Append the suffix via SelText, NOT by assigning .Text.  Assigning .Text
        ' to a ComboBox triggers the control's own case-INsensitive list lookup,
        ' which snaps the text to the FIRST matching list row's casing - proven
        ' 2026-08-06: tier 1 correctly chose 'test' (index 6), the assignment
        ' displayed 'Test' (index 0).  MatchEntry = fmMatchEntryNone does not
        ' prevent this; it only disables matching while typing.  SelText edits
        ' the text portion directly and performs no list lookup.
        ' Select everything after the typed portion (any leftover old suffix)
        ' and replace it in one SelText edit, then re-select the new suffix.
        cb.SelStart = Len(typed)
        cb.SelLength = Len(cb.Text) - Len(typed)
        cb.SelText = Mid(matched, Len(typed) + 1)
        cb.SelStart = Len(typed)
        cb.SelLength = Len(matched) - Len(typed)
        gStaffAutoCompleting = False
        DebugLog "AutoComplete[" & cb.Name & "]: display='" & cb.Text & "' (typed portion untouched)"
        If cb.Text <> typed & Mid(matched, Len(typed) + 1) Then
            DebugLog "AutoComplete[" & cb.Name & "]: *** control still rewrote the text - expected '" & _
                     typed & Mid(matched, Len(typed) + 1) & "'"
        End If
    Else
        DebugLog "AutoComplete[" & cb.Name & "]: no match - free text"
    End If
End Sub

' Handle backspace in Staff ComboBoxes (called from each Staff_N_KeyDown before HandleRowTabKey).
' When the user presses Backspace while an autocomplete suggestion is selected, dismiss the
' suggestion and keep only what the user has actually typed; do NOT wipe the entire field.
' Shift+Delete removes the highlighted dropdown entry from the saved history.
Private Sub HandleStaffKeyDown(cb As MSForms.comboBox, ByRef KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ' ---- Shift+Delete: remove the highlighted entry from history ----
    ' ListIndex >= 0 only after the user has highlighted or picked a list row
    ' (our SelText-based autocomplete never sets it), so this cannot fire from
    ' plain typing.  Removal is exact-case: deleting 'test' leaves 'Test'.
    ' No confirmation - a wrong delete self-heals, because sending a TIXI with
    ' that name re-saves it to the top of the list.
    If KeyCode = vbKeyDelete And (Shift And 1) = 1 Then
        If cb.ListIndex >= 0 Then
            Dim victim As String
            victim = cb.List(cb.ListIndex)
            Call RemoveStaffFromHistory(victim)
            Call RefreshStaffHistoryLists(cb.Name)
        End If
        KeyCode = 0
        Exit Sub
    End If

    If KeyCode = 8 And cb.SelLength > 0 Then
        ' Delete the selected suggestion via SelText, not by assigning .Text -
        ' a .Text assignment does a case-insensitive list lookup and snaps to the
        ' first matching row's casing (same trap as in HandleStaffAutoComplete).
        gStaffAutoCompleting = True
        cb.SelText = ""
        gStaffAutoCompleting = False
        KeyCode = 0
    End If
End Sub

' Initialize Staff ComboBoxes with history and autocomplete settings
Private Sub InitializeStaffComboBoxes()
    Dim i As Integer
    Dim comboBoxName As String
    Dim comboBox As Control
    Dim historyArray As Variant
    Dim j As Integer

    On Error Resume Next

    ' Load history from registry
    historyArray = LoadStaffHistory()

    ' Log the exact list and its order (most-recently-used first).  Autocomplete
    ' takes the FIRST match within each tier, so order decides between entries
    ' that are equal under the comparison - this line is what proves which one
    ' should have won during a test.
    On Error Resume Next
    Debug.Print "StaffHistory order: [" & Join(historyArray, "] [") & "]"

    For i = 1 To 10
        comboBoxName = "Staff_" & i
        Set comboBox = Me.Controls(comboBoxName)

        If Not comboBox Is Nothing Then
            ' Clear existing items
            comboBox.Clear

            ' Custom autocomplete is handled in Staff_N_Change / Staff_N_KeyDown events;
            ' disable the built-in matcher so it does not lock casing or wipe on backspace.
            comboBox.Style = fmStyleDropDownCombo
            comboBox.MatchEntry = fmMatchEntryNone

            ' Discoverability for the removal shortcut - hover tooltip, no layout change.
            comboBox.ControlTipText = "Shift+Delete removes the highlighted suggestion"

            ' Add history items to the combobox
            Dim historyCount As Integer
            historyCount = 0
            On Error Resume Next
            historyCount = UBound(historyArray) + 1
            On Error Resume Next

            If historyCount > 0 Then
                For j = 0 To UBound(historyArray)
                    comboBox.AddItem historyArray(j)
                Next j
            End If

            comboBox.Text = ""  ' Clear the text field
            Debug.Print "InitializeStaffComboBoxes: Initialized " & comboBoxName & " with " & historyCount & " history items"
        End If
        On Error Resume Next
    Next i

    On Error GoTo 0
    Debug.Print "InitializeStaffComboBoxes: Completed"
End Sub

' Load history to all Staff ComboBoxes (can be called to refresh)
Private Sub LoadHistoryToStaffBoxes()
    Dim i As Integer
    Dim comboBoxName As String
    Dim comboBox As Control
    Dim historyArray As Variant
    Dim j As Integer

    On Error Resume Next

    historyArray = LoadStaffHistory()

    For i = 1 To 10
        comboBoxName = "Staff_" & i
        Set comboBox = Me.Controls(comboBoxName)

        If Not comboBox Is Nothing Then
            comboBox.Clear

            If UBound(historyArray) >= 0 Then
                For j = 0 To UBound(historyArray)
                    comboBox.AddItem historyArray(j)
                Next j
            End If
        End If
        On Error Resume Next
    Next i

    On Error GoTo 0
End Sub

' Save all non-empty staff entries to history
Private Sub SaveAllStaffToHistory()
    Dim i As Integer
    Dim staffValue As String
    Dim staffControl As Control

    On Error Resume Next

    For i = 1 To 10
        On Error Resume Next
        Set staffControl = Me.Controls("Staff_" & i)
        If Not staffControl Is Nothing Then
            staffValue = Trim(staffControl.Text)
            If staffValue <> "" Then
                Call SaveStaffToHistory(staffValue)
                DebugLog "SaveAllStaffToHistory: Saved '" & staffValue & "' from Staff_" & i
            End If
        End If
        On Error Resume Next
    Next i

    On Error GoTo 0
    Debug.Print "SaveAllStaffToHistory: Completed"
End Sub

' Set date picker placeholders for Rdate fields
' Uses RDATE_PLACEHOLDER_TEXT constant (defined at top of module)
Private Sub SetRdatePlaceholders()
    Dim i As Integer
    Dim rdateControl As Control

    On Error Resume Next

    For i = 1 To 10
        Set rdateControl = Me.Controls("Rdate_" & i)
        If Not rdateControl Is Nothing Then
            ' If the field is empty, show placeholder text in grey
            If rdateControl.Text = "" Then
                rdateControl.Text = RDATE_PLACEHOLDER_TEXT
                rdateControl.ForeColor = RGB(169, 169, 169)  ' Gray color for placeholder
            Else
                ' If field already has content, show it in black
                rdateControl.ForeColor = RGB(0, 0, 0)  ' Black color for actual data
            End If

            Debug.Print "SetRdatePlaceholders: Initialized Rdate_" & i & " with placeholder"
        End If
        On Error Resume Next
    Next i

    On Error GoTo 0
    Debug.Print "SetRdatePlaceholders: Completed"
End Sub

' ============================================================================
' RDATE PLACEHOLDER ENTER/EXIT EVENT HANDLERS
' ============================================================================
' These handlers manage the placeholder text "MM/DD/YYYY" in grey
' - On Enter: Clear placeholder if it shows, set text to black
' - On Exit: Restore placeholder if field is empty

Private Sub Rdate_1_Enter()
    Call HandleRdateEnter(Me.Controls("Rdate_1"))
End Sub

Private Sub Rdate_1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Call HandleRdateExit(Me.Controls("Rdate_1"))
End Sub

Private Sub Rdate_2_Enter()
    Call HandleRdateEnter(Me.Controls("Rdate_2"))
End Sub

Private Sub Rdate_2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Call HandleRdateExit(Me.Controls("Rdate_2"))
End Sub

Private Sub Rdate_3_Enter()
    Call HandleRdateEnter(Me.Controls("Rdate_3"))
End Sub

Private Sub Rdate_3_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Call HandleRdateExit(Me.Controls("Rdate_3"))
End Sub

Private Sub Rdate_4_Enter()
    Call HandleRdateEnter(Me.Controls("Rdate_4"))
End Sub

Private Sub Rdate_4_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Call HandleRdateExit(Me.Controls("Rdate_4"))
End Sub

Private Sub Rdate_5_Enter()
    Call HandleRdateEnter(Me.Controls("Rdate_5"))
End Sub

Private Sub Rdate_5_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Call HandleRdateExit(Me.Controls("Rdate_5"))
End Sub

Private Sub Rdate_6_Enter()
    Call HandleRdateEnter(Me.Controls("Rdate_6"))
End Sub

Private Sub Rdate_6_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Call HandleRdateExit(Me.Controls("Rdate_6"))
End Sub

Private Sub Rdate_7_Enter()
    Call HandleRdateEnter(Me.Controls("Rdate_7"))
End Sub

Private Sub Rdate_7_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Call HandleRdateExit(Me.Controls("Rdate_7"))
End Sub

Private Sub Rdate_8_Enter()
    Call HandleRdateEnter(Me.Controls("Rdate_8"))
End Sub

Private Sub Rdate_8_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Call HandleRdateExit(Me.Controls("Rdate_8"))
End Sub

Private Sub Rdate_9_Enter()
    Call HandleRdateEnter(Me.Controls("Rdate_9"))
End Sub

Private Sub Rdate_9_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Call HandleRdateExit(Me.Controls("Rdate_9"))
End Sub

Private Sub Rdate_10_Enter()
    Call HandleRdateEnter(Me.Controls("Rdate_10"))
End Sub

Private Sub Rdate_10_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Call HandleRdateExit(Me.Controls("Rdate_10"))
End Sub

' Helper function: Handle when user enters a date field
Private Sub HandleRdateEnter(rdateControl As Control)
    On Error Resume Next

    ' If field contains the placeholder text, clear it
    If rdateControl.Text = RDATE_PLACEHOLDER_TEXT Then
        rdateControl.Text = ""
    End If

    ' Always set text color to black when editing
    rdateControl.ForeColor = RGB(0, 0, 0)

    ' Select all text for easy replacement
    rdateControl.SelStart = 0
    rdateControl.SelLength = Len(rdateControl.Text)

    Debug.Print "HandleRdateEnter: Cleared placeholder from " & rdateControl.Name
    On Error GoTo 0
End Sub

' Helper function: Handle when user exits a date field
Private Sub HandleRdateExit(rdateControl As Control)
    On Error Resume Next

    ' If field is empty, restore the placeholder
    If rdateControl.Text = "" Then
        rdateControl.Text = RDATE_PLACEHOLDER_TEXT
        rdateControl.ForeColor = RGB(169, 169, 169)  ' Gray color
        Debug.Print "HandleRdateExit: Restored placeholder in " & rdateControl.Name
    Else
        ' Field has content, ensure text is black
        rdateControl.ForeColor = RGB(0, 0, 0)
        Debug.Print "HandleRdateExit: Field has content in " & rdateControl.Name & ": " & rdateControl.Text
    End If

    On Error GoTo 0
End Sub

' Double-click an Rdate field to open the calendar picker.
Private Sub Rdate_1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True: Call OpenCalendarForField(1)
End Sub
Private Sub Rdate_2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True: Call OpenCalendarForField(2)
End Sub
Private Sub Rdate_3_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True: Call OpenCalendarForField(3)
End Sub
Private Sub Rdate_4_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True: Call OpenCalendarForField(4)
End Sub
Private Sub Rdate_5_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True: Call OpenCalendarForField(5)
End Sub
Private Sub Rdate_6_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True: Call OpenCalendarForField(6)
End Sub
Private Sub Rdate_7_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True: Call OpenCalendarForField(7)
End Sub
Private Sub Rdate_8_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True: Call OpenCalendarForField(8)
End Sub
Private Sub Rdate_9_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True: Call OpenCalendarForField(9)
End Sub
Private Sub Rdate_10_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True: Call OpenCalendarForField(10)
End Sub

' Opens the HTML calendar for the given Rdate field and positions it below the field.
Private Sub OpenCalendarForField(fieldNumber As Integer)
    Dim dbgStep As String
    On Error GoTo ErrHandler

    dbgStep = "Form_Number_onfocus"
    Me.Form_Number_onfocus = CStr(fieldNumber)

    ' ---- OLD: modeless VBA calendar (CalendarForm1) ----
    ' Me.CalendarIsOpen = True
    ' CalendarForm1.Show vbModeless
    ' ---- END OLD ----

    dbgStep = "reading rdCtl"
    Dim existingDate As String
    existingDate = ""
    Dim anchorLeft As Single, anchorBottom As Single, hasAnchor As Boolean
    On Error Resume Next
    Dim rdCtl As Object
    Set rdCtl = Me.Controls("Rdate_" & fieldNumber)
    If Not rdCtl Is Nothing Then
        Dim rdTxt As String
        Dim exDt   As Date
        rdTxt = CleanDateString(rdCtl.Text)
        ' Parse with the form's own M/D convention. Never hand the raw text to
        ' IsDate/CDate - those follow the system locale, so on a D/M machine
        ' "7/8" (7 Aug) would come back as 8 Jul with month and day swapped.
        If rdTxt <> "" Then
            If IsValidRdate(rdTxt) Then
                exDt = ParseDateExplicit(rdTxt)
                ' Hand over an unambiguous Y/M/D string the picker cannot misread
                existingDate = Year(exDt) & "/" & Month(exDt) & "/" & Day(exDt)
            End If
        End If
        anchorLeft = rdCtl.Left
        anchorBottom = rdCtl.Top + rdCtl.Height
        If Err.Number = 0 Then hasAnchor = True
    End If
    Set rdCtl = Nothing
    Err.Clear
    On Error GoTo ErrHandler

    dbgStep = "CalPickerForm.InitFor"
    Me.CalendarIsOpen = True
    CalPickerForm.InitFor Date, existingDate, fieldNumber

    dbgStep = "positioning"
    If hasAnchor Then
        CalPickerForm.Left = Me.Left + anchorLeft
        CalPickerForm.Top = Me.Top + anchorBottom + 10
    End If

    dbgStep = "CalPickerForm.Show"
    CalPickerForm.Show vbModeless   ' returns immediately; result via OnDatePicked
    Exit Sub
ErrHandler:
    Me.CalendarIsOpen = False
    MsgBox "Error at [" & dbgStep & "]: " & Err.Description & " (Err " & Err.Number & ")", vbCritical, "Calendar Error"
End Sub

' Called by CalPickerForm when the user picks a date, cancels, or closes the picker
Public Sub OnDatePicked(fieldNumber As Integer, selectedDate As String)
    Me.CalendarIsOpen = False
    If selectedDate <> "" Then
        On Error Resume Next
        Me.Controls("Rdate_" & fieldNumber).Text = selectedDate
        On Error GoTo 0
        Call HandleRdateExit(Me.Controls("Rdate_" & fieldNumber))
    End If
End Sub

' ============================================================================
' ROW-MAJOR TAB-KEY OVERRIDE
' ============================================================================
' The form designer's natural tab order is column-major:
'   Rdate_1 → Rdate_2 → ... → Staff_1 → Staff_2 → ... → Remark_1 → ...
' But users expect ROW-major navigation across each line:
'   Rdate_N → Staff_N → Remark_N → RemarkPrefix_N → Rdate_(N+1) → ...
'
' These KeyDown handlers intercept the Tab key on every row field and redirect
' focus to the next field on the same row (or first field of the next row).
' Shift+Tab is left alone so reverse navigation still uses the designer order.
' For RemarkPrefix_10 (last cell of last row), the override is skipped so
' default Tab can move on to whatever button/control comes after the rows.

' ---- Rdate row (Tab → Staff on same row) ----
Private Sub Rdate_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Rdate_1", KeyCode, Shift)
End Sub
Private Sub Rdate_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Rdate_2", KeyCode, Shift)
End Sub
Private Sub Rdate_3_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Rdate_3", KeyCode, Shift)
End Sub
Private Sub Rdate_4_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Rdate_4", KeyCode, Shift)
End Sub
Private Sub Rdate_5_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Rdate_5", KeyCode, Shift)
End Sub
Private Sub Rdate_6_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Rdate_6", KeyCode, Shift)
End Sub
Private Sub Rdate_7_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Rdate_7", KeyCode, Shift)
End Sub
Private Sub Rdate_8_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Rdate_8", KeyCode, Shift)
End Sub
Private Sub Rdate_9_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Rdate_9", KeyCode, Shift)
End Sub
Private Sub Rdate_10_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Rdate_10", KeyCode, Shift)
End Sub

' ---- Staff row (Tab → Remark on same row; Backspace → dismiss autocomplete) ----
Private Sub Staff_1_Change()
    Call HandleStaffAutoComplete(Staff_1)
End Sub
Private Sub Staff_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleStaffKeyDown(Staff_1, KeyCode, Shift)
    Call HandleRowTabKey("Staff_1", KeyCode, Shift)
End Sub
Private Sub Staff_2_Change()
    Call HandleStaffAutoComplete(Staff_2)
End Sub
Private Sub Staff_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleStaffKeyDown(Staff_2, KeyCode, Shift)
    Call HandleRowTabKey("Staff_2", KeyCode, Shift)
End Sub
Private Sub Staff_3_Change()
    Call HandleStaffAutoComplete(Staff_3)
End Sub
Private Sub Staff_3_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleStaffKeyDown(Staff_3, KeyCode, Shift)
    Call HandleRowTabKey("Staff_3", KeyCode, Shift)
End Sub
Private Sub Staff_4_Change()
    Call HandleStaffAutoComplete(Staff_4)
End Sub
Private Sub Staff_4_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleStaffKeyDown(Staff_4, KeyCode, Shift)
    Call HandleRowTabKey("Staff_4", KeyCode, Shift)
End Sub
Private Sub Staff_5_Change()
    Call HandleStaffAutoComplete(Staff_5)
End Sub
Private Sub Staff_5_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleStaffKeyDown(Staff_5, KeyCode, Shift)
    Call HandleRowTabKey("Staff_5", KeyCode, Shift)
End Sub
Private Sub Staff_6_Change()
    Call HandleStaffAutoComplete(Staff_6)
End Sub
Private Sub Staff_6_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleStaffKeyDown(Staff_6, KeyCode, Shift)
    Call HandleRowTabKey("Staff_6", KeyCode, Shift)
End Sub
Private Sub Staff_7_Change()
    Call HandleStaffAutoComplete(Staff_7)
End Sub
Private Sub Staff_7_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleStaffKeyDown(Staff_7, KeyCode, Shift)
    Call HandleRowTabKey("Staff_7", KeyCode, Shift)
End Sub
Private Sub Staff_8_Change()
    Call HandleStaffAutoComplete(Staff_8)
End Sub
Private Sub Staff_8_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleStaffKeyDown(Staff_8, KeyCode, Shift)
    Call HandleRowTabKey("Staff_8", KeyCode, Shift)
End Sub
Private Sub Staff_9_Change()
    Call HandleStaffAutoComplete(Staff_9)
End Sub
Private Sub Staff_9_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleStaffKeyDown(Staff_9, KeyCode, Shift)
    Call HandleRowTabKey("Staff_9", KeyCode, Shift)
End Sub
Private Sub Staff_10_Change()
    Call HandleStaffAutoComplete(Staff_10)
End Sub
Private Sub Staff_10_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleStaffKeyDown(Staff_10, KeyCode, Shift)
    Call HandleRowTabKey("Staff_10", KeyCode, Shift)
End Sub

' ---- Remark row (Tab → RemarkPrefix on same row) ----
Private Sub Remark_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Remark_1", KeyCode, Shift)
End Sub
Private Sub Remark_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Remark_2", KeyCode, Shift)
End Sub
Private Sub Remark_3_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Remark_3", KeyCode, Shift)
End Sub
Private Sub Remark_4_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Remark_4", KeyCode, Shift)
End Sub
Private Sub Remark_5_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Remark_5", KeyCode, Shift)
End Sub
Private Sub Remark_6_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Remark_6", KeyCode, Shift)
End Sub
Private Sub Remark_7_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Remark_7", KeyCode, Shift)
End Sub
Private Sub Remark_8_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Remark_8", KeyCode, Shift)
End Sub
Private Sub Remark_9_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Remark_9", KeyCode, Shift)
End Sub
Private Sub Remark_10_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("Remark_10", KeyCode, Shift)
End Sub

' ---- RemarkPrefix row (Tab → Rdate of NEXT row; last row falls through) ----
Private Sub RemarkPrefix_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("RemarkPrefix_1", KeyCode, Shift)
End Sub
Private Sub RemarkPrefix_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("RemarkPrefix_2", KeyCode, Shift)
End Sub
Private Sub RemarkPrefix_3_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("RemarkPrefix_3", KeyCode, Shift)
End Sub
Private Sub RemarkPrefix_4_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("RemarkPrefix_4", KeyCode, Shift)
End Sub
Private Sub RemarkPrefix_5_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("RemarkPrefix_5", KeyCode, Shift)
End Sub
Private Sub RemarkPrefix_6_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("RemarkPrefix_6", KeyCode, Shift)
End Sub
Private Sub RemarkPrefix_7_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("RemarkPrefix_7", KeyCode, Shift)
End Sub
Private Sub RemarkPrefix_8_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("RemarkPrefix_8", KeyCode, Shift)
End Sub
Private Sub RemarkPrefix_9_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call HandleRowTabKey("RemarkPrefix_9", KeyCode, Shift)
End Sub
Private Sub RemarkPrefix_10_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ' Last cell of last row — let default Tab fire so focus moves to the buttons.
    Call HandleRowTabKey("RemarkPrefix_10", KeyCode, Shift)
End Sub

' Shared handler.  Looks up the "next" control on the same row (or first
' control of the next row) for Tab, OR the "previous" control for Shift+Tab,
' and redirects focus there, swallowing the keystroke so the form's default
' column-major tab order does not also fire.
'
' Shift bitmask (from MSForms): 1 = Shift, 2 = Ctrl, 4 = Alt.
' We only intercept plain Tab and plain Shift+Tab.  Ctrl/Alt combinations
' fall through to default behaviour.
Private Sub HandleRowTabKey(srcCtrlName As String, ByRef KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Const VK_TAB As Integer = 9
    Const SHIFT_MASK As Integer = 1
    If KeyCode <> VK_TAB Then Exit Sub

    Dim destCtrl As String
    Dim direction As String

    Select Case Shift
        Case 0
            destCtrl = NextRowFieldName(srcCtrlName)
            direction = "Tab"
        Case SHIFT_MASK
            destCtrl = PrevRowFieldName(srcCtrlName)
            direction = "Shift+Tab"
        Case Else
            Exit Sub   ' Ctrl/Alt held — leave alone
    End Select

    If destCtrl = "" Then Exit Sub   ' no override defined, let default fire

    On Error Resume Next
    Me.Controls(destCtrl).SetFocus
    If Err.Number = 0 Then
        KeyCode = 0   ' suppress default tab navigation
        Debug.Print direction & " redirect: " & srcCtrlName & " → " & destCtrl
    Else
        Debug.Print direction & " redirect FAILED for " & srcCtrlName & " → " & destCtrl & ": " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
End Sub

' Mapping table: given the current row field, return the NEXT one in
' row-major order.  Return "" to let default Tab navigation take over.
Private Function NextRowFieldName(srcCtrlName As String) As String
    Dim parts() As String
    parts = Split(srcCtrlName, "_")
    If UBound(parts) < 1 Then
        NextRowFieldName = ""
        Exit Function
    End If

    Dim baseName As String, rowNum As Integer
    baseName = parts(0)
    rowNum = CInt(parts(1))

    Select Case baseName
        Case "Rdate"
            NextRowFieldName = "Staff_" & rowNum
        Case "Staff"
            NextRowFieldName = "Remark_" & rowNum
        Case "Remark"
            NextRowFieldName = "RemarkPrefix_" & rowNum
        Case "RemarkPrefix"
            If rowNum < 10 Then
                NextRowFieldName = "Rdate_" & (rowNum + 1)
            Else
                NextRowFieldName = ""   ' last cell of last row — fall through
            End If
        Case Else
            NextRowFieldName = ""
    End Select
End Function

' Reverse mapping for Shift+Tab.  This is the exact inverse of
' NextRowFieldName, so the user can walk backward through the same sequence.
Private Function PrevRowFieldName(srcCtrlName As String) As String
    Dim parts() As String
    parts = Split(srcCtrlName, "_")
    If UBound(parts) < 1 Then
        PrevRowFieldName = ""
        Exit Function
    End If

    Dim baseName As String, rowNum As Integer
    baseName = parts(0)
    rowNum = CInt(parts(1))

    Select Case baseName
        Case "Rdate"
            If rowNum > 1 Then
                PrevRowFieldName = "RemarkPrefix_" & (rowNum - 1)
            Else
                PrevRowFieldName = ""   ' first cell of first row — fall through
            End If
        Case "Staff"
            PrevRowFieldName = "Rdate_" & rowNum
        Case "Remark"
            PrevRowFieldName = "Staff_" & rowNum
        Case "RemarkPrefix"
            PrevRowFieldName = "Remark_" & rowNum
        Case Else
            PrevRowFieldName = ""
    End Select
End Function

' ============================================================================
' DATE VALIDATION
' ============================================================================

' Returns True if rawText is a valid date in M/D or M/D/YYYY format.
' Empty / blank input returns True (emptiness is checked separately).
Private Function IsValidRdate(rawText As String) As Boolean
    Dim cleaned As String
    Dim parts() As String
    Dim m As Long, d As Long, Y As Long
    Dim testDt As Date

    cleaned = CleanDateString(rawText)
    If cleaned = "" Then IsValidRdate = True: Exit Function

    On Error GoTo BadDate

    parts = Split(cleaned, "/")
    If UBound(parts) < 1 Or UBound(parts) > 2 Then GoTo BadDate

    m = CLng(Trim(parts(0)))
    d = CLng(Trim(parts(1)))

    If UBound(parts) = 2 And Trim(parts(2)) <> "" Then
        Y = CLng(Trim(parts(2)))
        If Y < 100 Then Y = Y + 2000
    Else
        Y = FormOpenYear
    End If

    If m < 1 Or m > 12 Then GoTo BadDate
    If d < 1 Or d > 31 Then GoTo BadDate
    If Y < 1900 Or Y > 2100 Then GoTo BadDate

    ' DateSerial wraps invalid days (e.g. Feb 30 → Mar 2); catch that
    testDt = DateSerial(Y, m, d)
    If Month(testDt) <> m Or Day(testDt) <> d Or Year(testDt) <> Y Then GoTo BadDate

    IsValidRdate = True
    Exit Function
BadDate:
    IsValidRdate = False
End Function

' Validates all non-empty Rdate fields before the form is submitted.
' Collects ALL errors across all rows and shows them in a single popup.
' Focuses the first invalid field so the user can start editing immediately.
Private Function ValidateAllRdates() As Boolean
    Dim i            As Integer
    Dim txt          As String
    Dim rdCtl        As Control
    Dim parsedDt     As Date
    Dim errMsg       As String
    Dim errorCount   As Integer
    Dim firstBadCtl  As Control
    Dim firstBadRow  As Integer
    Dim hasFormatErr As Boolean

    errMsg = ""
    errorCount = 0
    hasFormatErr = False

    For i = 1 To 10
        Set rdCtl = Nothing
        On Error Resume Next
        Set rdCtl = Me.Controls("Rdate_" & i)
        On Error GoTo 0
        If rdCtl Is Nothing Then GoTo NextField

        txt = Trim(rdCtl.Text)
        If CleanDateString(txt) = "" Then GoTo NextField   ' empty / placeholder

        If Not IsValidRdate(txt) Then
            If firstBadCtl Is Nothing Then Set firstBadCtl = rdCtl: firstBadRow = i
            errMsg = errMsg & "  Row " & i & ":  """ & txt & """ - not a valid date" & vbCrLf
            errorCount = errorCount + 1
            hasFormatErr = True
        Else
            ' Only check past-date / weekend / holiday when format is valid
            ' (avoids double-errors on the same row). Same rules and order the
            ' calendar picker enforces, so typed and picked dates agree.
            parsedDt = ParseDateExplicit(CleanDateString(txt))
            If parsedDt < Date Then
                If firstBadCtl Is Nothing Then Set firstBadCtl = rdCtl: firstBadRow = i
                errMsg = errMsg & "  Row " & i & ":  """ & txt & """ - already passed  (today is " & Format(Date, "M/D/YYYY") & ")" & vbCrLf
                errorCount = errorCount + 1
            ElseIf Weekday(parsedDt, vbSunday) = 1 Or Weekday(parsedDt, vbSunday) = 7 Then
                If firstBadCtl Is Nothing Then Set firstBadCtl = rdCtl: firstBadRow = i
                errMsg = errMsg & "  Row " & i & ":  """ & txt & """ - falls on a " & IIf(Weekday(parsedDt, vbSunday) = 7, "Saturday", "Sunday") & vbCrLf
                errorCount = errorCount + 1
            ElseIf IsPublicHoliday(parsedDt) Then
                If firstBadCtl Is Nothing Then Set firstBadCtl = rdCtl: firstBadRow = i
                errMsg = errMsg & "  Row " & i & ":  """ & txt & """ - falls on a public holiday" & vbCrLf
                errorCount = errorCount + 1
            End If
        End If

NextField:
    Next i

    If errorCount > 0 Then
        ' Focus the first bad field so the user can start editing right away
        If Not firstBadCtl Is Nothing Then
            On Error Resume Next
            firstBadCtl.SetFocus
            On Error GoTo 0
        End If

        Dim title As String
        title = "Check Your Dates  (" & errorCount & IIf(errorCount = 1, " error", " errors") & ")"

        Dim body As String
        body = "Please correct the following before continuing:" & vbCrLf & vbCrLf & errMsg

        Dim footer As String
        footer = ""
        If hasFormatErr Then
            footer = "Accepted format:  M/D  (e.g. 7/25)  or  M/D/YYYY  (e.g. 7/25/2026)"
        End If

        MsgBox body & vbCrLf & footer, vbExclamation, title
        ValidateAllRdates = False
    Else
        ValidateAllRdates = True
    End If
End Function

Private Sub CommandButton1_Click()
    Debug.Print "=== CommandButton1_Click STARTED ==="
    
    'Find the target email window and set it active on 20261005
    'Dim foundReply As Boolean ' set it in private on 20261006
    Dim ojbInspectors As Outlook.Inspectors
    Dim olInspector As Outlook.inspector
    Set ojbInspectors = Application.Inspectors
    Me.m_foundReply = False

    ' Loop through each open window
    For Each objInspector In ojbInspectors

        ' Check if it is a reply email window by matching caption
        If objInspector.Caption = m_CurrentOwnerCaption Then

            ' Bring the target reply window to the front
            Set olInspector = objInspector

            'AppActivate objInspector.Caption
            Me.m_TargetMail = objInspector.CurrentItem

            'MsgBox "Found and activated reply window: " & oItem.Subject, vbInformation
            Me.m_foundReply = True
            Exit For ' Stop looping once the reply window is found
        End If
    Next objInspector
    
    If Not Me.m_foundReply Then
        MsgBox "Email window (" & client.m_CurrentOwnerCaption & ") was closed. Please mark Rdate again.", vbExclamation
        client.ReleaseGlobalLock
        Unload Me
        Exit Sub
    End If
    
    'End of Find the target email window and set it active on 20261005
    
    Call PerfBegin("OK click")

    If Not ValidateAllRdates() Then Exit Sub
    Call PerfMark("validation (incl. holiday check)")

    ' IMPORTANT: Do NOT access Outlook objects in the initial check
    ' Accessing Outlook objects can cause deadlock when Outlook is in modal state
    ' (e.g., attachment dialog, compose window, etc.)
    ' Instead, just proceed with form processing and handle errors gracefully

    On Error GoTo ErrHandler

    ReDim R_rec_A(4, 10) As String

    Test_mode = "N"

    Call ReadFirstLineOfEmail

    For II = 1 To 10
        Call Save_all_Click(II)
    Next

    ' Sort R_rec_A by date (column 1) using locale-independent parsing
    Call SortRRecArrayByDate(R_rec_A)


    For i = 1 To UBound(R_rec_A, 2)

      Debug.Print R_rec_A(1, i) & " - " & R_rec_A(2, i) & " - " & R_rec_A(3, i) & " - " & R_rec_A(4, i) & " - " & i & " || "

    Next

    ' Require at least one date field to be filled before proceeding
    Dim hasAnyDate As Boolean
    hasAnyDate = False
    Dim chk As Integer
    For chk = 1 To 10
        If Not (IsNull(R_rec_A(1, chk)) Or R_rec_A(1, chk) = "R" Or Trim(R_rec_A(1, chk)) = "") Then
            hasAnyDate = True
            Exit For
        End If
    Next chk
    If Not hasAnyDate Then
        MsgBox "Please fill in at least one Reminder Date before clicking OK.", vbExclamation, "Reminder Date Required"
        Exit Sub
    End If

    ' Collect all entries for batch processing (performance optimization)
    Dim allEntries() As String
    Dim entryCount As Integer
    entryCount = 0

    Call PerfMark("row scan + sort")
    Debug.Print "=== Collecting entries for batch processing ==="

    For i = 1 To 10
        ' Check if date field has a valid date (not empty and not just "R")
        If Not (IsNull(R_rec_A(1, i)) Or R_rec_A(1, i) = "R" Or Trim(R_rec_A(1, i)) = "") Then
            ' Process date format: remove year if current year
            R_DATE_VAL = FormatDateForDisplay(R_rec_A(1, i))

            ' Only add entry if it has at least a date value (staff and remark can be empty)
            ' This filters out completely empty TIXI lines
            If Len(Trim(R_DATE_VAL)) > 0 Then
                ' Resize array to accommodate new entry
                ReDim Preserve allEntries(entryCount)

                ' Default empty staff to the primary account sender name
                Dim staffEntry As String
                staffEntry = Trim(R_rec_A(2, i))
                If staffEntry = "" Then staffEntry = gSenderName

                ' Store the entry data (date, staff, remark)
                allEntries(entryCount) = R_DATE_VAL & "|" & staffEntry & "|" & R_rec_A(3, i)

                Debug.Print "Entry " & (entryCount + 1) & ": " & allEntries(entryCount)
                entryCount = entryCount + 1
            Else
                Debug.Print "Skipping entry " & i & " - empty date after formatting"
            End If
        Else
            Debug.Print "Skipping entry " & i & " - empty or invalid date: '" & R_rec_A(1, i) & "'"
        End If
    Next

    If entryCount > 0 Then
    
        Debug.Print "=== Sorting " & entryCount & " entries by date ==="
        Call SortEntriesByDate(allEntries, entryCount)

        Debug.Print "=== Making single call to AddAllEntriesToCurrentEmail with " & entryCount & " sorted entries ==="
        Call PerfMark("collect + sort entries")
        Call ClearTIXILinesFromEmail
        Call PerfMark("ClearTIXILinesFromEmail")
        Call AddAllEntriesToCurrentEmail(allEntries)
    Else
        Debug.Print "No valid entries found - skipping email update"
    End If

    ' Save all staff entries to history (safety net for rows with empty dates)
    Call PerfMark("AddAllEntriesToCurrentEmail")
    Call SaveAllStaffToHistory
    Call PerfMark("SaveAllStaffToHistory")

    Unload Me
    Exit Sub

ErrHandler:
    Debug.Print "Error in CommandButton1_Click: " & Err.Description
    MsgBox "Please open an email for editing or select an email in Outlook before using this plugin." & vbCrLf & vbCrLf & "You can either:" & vbCrLf & "1. Open an email in the editor window, or" & vbCrLf & "2. Select an email in the main Outlook window", vbExclamation, "No Email Available"
    Unload Me
End Sub

' Helper function to format date for display (remove year if current year)
Private Function FormatDateForDisplay(originalDate As Variant) As String
    Dim cleaned As String
    Dim parts() As String
    Dim Y As Integer
    Dim m As Integer, d As Integer

    cleaned = CleanDateString(originalDate)
    If cleaned = "" Then
        FormatDateForDisplay = ""
        Exit Function
    End If

    parts = Split(cleaned, "/")
    If UBound(parts) >= 2 Then
        ' Remove leading zeros from month and day
        m = val(parts(0))
        d = val(parts(1))
        Y = val(parts(2))
        If Y = FormOpenYear Then
            FormatDateForDisplay = "R" & m & "/" & d
        Else
            FormatDateForDisplay = "R" & m & "/" & d & "/" & Y
        End If
    Else
        FormatDateForDisplay = "R" & cleaned
    End If
End Function

' Sort R_rec_A array by date (column 1) in ascending order
' Uses locale-independent date parsing to avoid DD/MM vs MM/DD issues
Private Sub SortRRecArrayByDate(ByRef arr As Variant)
    Dim i As Integer, j As Integer
    Dim temp As Variant
    Dim date1 As Date, date2 As Date
    Dim dateStr1 As String, dateStr2 As String

    ' Only sort POPULATED slots.  The array always has 10 rows, and an empty slot
    ' parses to today's date — so empties sorted ahead of real future dates and
    ' kept displacing them, producing repeated pointless swaps (8 for 2 real
    ' entries) and ~90 date parses per click.  The end result was only correct
    ' because the collection loop skipped the empties afterwards.
    For i = 1 To UBound(arr, 2)
        If Trim(Nz(arr(1, i), "")) = "" Then GoTo NextOuter
        For j = i + 1 To UBound(arr, 2)
            If Trim(Nz(arr(1, j), "")) = "" Then GoTo NextInner

            dateStr1 = Replace(arr(1, i), "R", "")
            dateStr2 = Replace(arr(1, j), "R", "")

            ' Parse dates explicitly (MM/DD/YYYY format)
            date1 = ParseDateExplicit(dateStr1)
            date2 = ParseDateExplicit(dateStr2)

            ' Swap if date1 > date2 (ascending order)
            If date1 > date2 Then
                ' Swap entire row
                For k = 1 To 4
                    temp = arr(k, i)
                    arr(k, i) = arr(k, j)
                    arr(k, j) = temp
                Next k
                DebugLog "Swapped: " & dateStr1 & " with " & dateStr2
            End If
NextInner:
        Next j
NextOuter:
    Next i
End Sub

' Helper function to sort entries by date in ascending order
Private Sub SortEntriesByDate(ByRef entries() As String, entryCount As Integer)
    Dim i As Integer, j As Integer
    Dim temp As String
    Dim date1 As Date, date2 As Date
    Dim datePart1 As String, datePart2 As String

    For i = 0 To entryCount - 2
        For j = i + 1 To entryCount - 1
            ' Extract date parts from entries (format: "date|staff|remark")
            datePart1 = Split(entries(i), "|")(0)  ' Get date part
            datePart2 = Split(entries(j), "|")(0)  ' Get date part

            ' Convert to actual dates for comparison using locale-independent parsing
            date1 = ParseDateExplicit(datePart1)
            date2 = ParseDateExplicit(datePart2)

            ' Sort in ascending order (earlier dates first)
            If date1 > date2 Then
                temp = entries(i)
                entries(i) = entries(j)
                entries(j) = temp
                DebugLog "Swapped: " & datePart1 & " with " & datePart2
            End If
        Next j
    Next i
End Sub

' Parse date string explicitly as MM/DD/YYYY or MM/DD format (locale-independent)
' Avoids issues with CDate() and IsDate() which depend on system locale
Private Function ParseDateExplicit(dateStr As String) As Date
    Dim parts() As String
    Dim m As Long, d As Long, Y As Long
    
    On Error GoTo BadDate
    
    dateStr = CleanDateString(dateStr)
    If dateStr = "" Then GoTo BadDate
    
    parts = Split(dateStr, "/")
    
    m = CLng(parts(0))
    d = CLng(parts(1))
    
    If UBound(parts) >= 2 And Trim(parts(2)) <> "" Then
        Y = CLng(parts(2))
        If Y < 100 Then Y = Y + 2000
    Else
        Y = FormOpenYear
    End If
    
    ParseDateExplicit = DateSerial(Y, m, d)
    Exit Function
    
BadDate:
    ParseDateExplicit = Date   ' 解析失敗就用今天
End Function

' Optimized function to add all entries in a single email body update
Sub AddAllEntriesToCurrentEmail(allEntries() As String)
    Debug.Print "=== AddAllEntriesToCurrentEmail STARTED ==="

    Dim olItem As Object
    Dim i As Integer
    Dim entryParts() As String
    Dim dateVal As String, staffVal As String, remarkVal As String

    On Error GoTo ErrHandler
    
    ' Try to insert at cursor position using WordEditor (Inspector mode)
    Dim olInspector As Outlook.inspector
    Dim olExplorer As Outlook.Explorer
    Dim olSelection As Outlook.Selection
    Dim wordSelection As Object
    Dim wordParagraph As Object
    Dim paragraphText As String
    Dim paragraphTextWithoutMark As String
    Dim wordRange As Object
    Dim textInserted As Boolean
    'Dim activeWindowType As String

    textInserted = False
    'start of No need active window as Inspector after 20261005
    '--------
    'set active explorer to outlook first
    Dim olExp As Outlook.Explorer
    Set olExp = Application.ActiveExplorer
    
    For Each objexplorer In Application.Explorers
        If objexplorer.CurrentFolder.Name = client.m_email.Parent Then
            objexplorer.Activate
            Exit For
        End If
    Next objexplorer
      
    activeWindowType = TypeName(Application.ActiveWindow)
    Debug.Print "Active window type: " & activeWindowType
    '--------
    'End of No need active window as Inspector after 20261005

    
    'Find the target email window and set it active on 20261005
    'Dim foundReply As Boolean
    Dim ojbInspectors As Outlook.Inspectors
    
    Set ojbInspectors = Application.Inspectors
    Me.m_foundReply = False
    
    ' Loop through each open window
    For Each objInspector In ojbInspectors
             
             
        ' Check if it is a reply email window by matching caption
        If objInspector.Caption = m_CurrentOwnerCaption Then
                
            ' Bring the target reply window to the front
            Set olInspector = objInspector
            'objInspector.Activite
                
            'MsgBox "Found and activated reply window: " & oItem.Subject, vbInformation
            Me.m_foundReply = True
            Exit For ' Stop looping once the reply window is found
        End If
    Next objInspector
    
    'End of Find the target email window and set it active on 20261005
    
     ' Handle Inspector mode (email editing window)
    'If activeWindowType = "Inspector" Then
    If foundReply = True Then
        Debug.Print "Inspector mode detected"
        'Set olInspector = Application.ActiveInspector

        If Not olInspector Is Nothing Then
            olInspector.Activate
            Set olItem = olInspector.CurrentItem
            olItem.Display
            Set olExplorer = Application.ActiveExplorer
            'Set the explorer folder
            Set olExplorer.CurrentFolder = olItem.Parent
            olExplorer.ClearSelection
            olExplorer.AddToSelection olItem
                        
            If Not olItem Is Nothing And olItem.Class = olMail Then
                Debug.Print "Inspector mode: Email item found"

                If olInspector.IsWordMail And olInspector.EditorType = olEditorWord Then
                    Debug.Print "Email uses Word editor, inserting text at cursor position"

                    ' Get the Word editor selection
                    Dim jobDoc As Object
                    Set jobDoc = olInspector.WordEditor
                    Set wordSelection = olInspector.WordEditor.Application.Selection
                    Dim wdDoc As Object 'Word.Document
                    Dim wdRange As Object 'Word.Range
                    
                    Set wdDoc = olInspector.WordEditor

                    ' Move to top of email body if flag is set
                    If INSERT_TIXI_AT_TOP Then
                        Debug.Print "INSERT_TIXI_AT_TOP is True - moving to top of email body"
                        ' Collapse first so we don't replace existing selected content
                        wordSelection.Collapse 1    ' wdCollapseStart
                        ' Move cursor to the beginning of the document without extending selection
                        wordSelection.HomeKey 6, 0  ' wdStory, wdMove
                    End If
                    
                    'Add for email doc location as begining on 20261006
                    If INSERT_TIXI_AT_TOP Then
                        Set wdRange = wdDoc.Range(0, 0)
                    End If
                    'end of Add for email doc location as begining on 20261006

                    ' Get the paragraph containing the cursor
                    Set wordParagraph = wordSelection.Paragraphs(1)
                    paragraphText = wordParagraph.Range.Text
                    Debug.Print "Current paragraph text: [" & paragraphText & "]"

                    ' Remove the paragraph mark (last character) and check if there's actual text
                    If Len(paragraphText) > 0 Then
                        paragraphTextWithoutMark = Left(paragraphText, Len(paragraphText) - 1)
                    Else
                        paragraphTextWithoutMark = ""
                    End If
                    
                    
                    ' No line break is needed before when inserting at top
                    ' The TIXI lines will be inserted and then a line break will follow them
                    If INSERT_TIXI_AT_TOP Then
                        Debug.Print "Inserting TIXI lines at top of email body - no line break before"
                    ElseIf Len(Trim(paragraphTextWithoutMark)) > 0 Then
                        wordSelection.TypeText vbCrLf
                    Else
                        Debug.Print "Paragraph is empty, inserting text directly"
                    End If

                    ' Insert each entry at cursor position
                    On Error Resume Next
                    For i = 0 To UBound(allEntries)
                        ' Split the entry data (date|staff|remark)
                        entryParts = Split(allEntries(i), "|")
                        dateVal = entryParts(0)
                        staffVal = entryParts(1)
                        remarkVal = entryParts(2)

                        ' Build text for this entry
                        Dim tixiText As String

                        ' Check if both staff and remark are empty
                        If Trim(staffVal) = "" And Trim(remarkVal) = "" Then
                            ' Simplified format: TIXI R[date] (no separators)
                            ' dateVal already contains "R1/12" format
                            tixiText = "TIXI " & dateVal
                            Debug.Print "Added entry " & (i + 1) & " (simplified): " & dateVal
                        Else
                            ' Full format: TIXI R[date] | [staff] | [remark]
                            ' dateVal already contains "R1/12" format
                            tixiText = "TIXI " & dateVal & " | " & staffVal

                            ' Only add the final separator and remark if remark is not empty
                            If Trim(remarkVal) <> "" Then
                                tixiText = tixiText & " | " & remarkVal
                            End If

                            Debug.Print "Added entry " & (i + 1) & ": " & dateVal & " | " & staffVal & " | " & remarkVal
                        End If

                        ' Insert text at cursor position
                        'Dim wdDoc As Object 'Word.Document
                        'Dim wdRange As Object 'Word.Range
                        Dim wdContent As Object 'Word.Content
                        Set wdDoc = olInspector.WordEditor
                    
                        Set wdRange = wdDoc.Range(0, 0) 'Go to the top of the email body
                        wdRange.InsertBefore tixiText & vbCrLf
                        'wordSelection.typeText tixiText & vbCrLf
                        
                        'change from insert text at cursor position to specified reply email
                        

                        ' Apply formatting to the entire line (make it bold and 16pt)
                        'Set wordRange = wordSelection.Range
                        Set wordRange = wdRange
                        wordRange.MoveStart 1, -(Len(tixiText) + 1)  ' Move back to start of inserted text
                        wordRange.MoveEnd 1, -1  ' Exclude the line break

                        ' Make the entire line bold and 16pt font size
                        With wordRange.Font
                            .Bold = True
                            .Size = 16
                        End With
                        Debug.Print "Applied bold and 16pt formatting to: " & tixiText

                        ' Now highlight just the date portion in yellow
                        ' dateVal contains the date in format "R1/12" or "R1/12/26"
                        Dim dateStartPos As Integer
                        dateStartPos = InStr(tixiText, dateVal)

                        If dateStartPos > 0 Then
                            ' Create a range for just the date portion (dateVal)
                            'Set wordRange = wordSelection.Range
                            Set wdRange = wdDoc.Range(0, 0) 'Go to the top of the email body
                            wordRange.MoveStart 1, -(Len(tixiText) + 1)  ' Move back to start of inserted text
                            wordRange.MoveStart 1, dateStartPos - 1  ' Move to start of dateVal
                            wordRange.MoveEnd 1, -(Len(tixiText) - dateStartPos - Len(dateVal) + 1)  ' Move to end of dateVal

                            ' Trim the range to exclude any trailing spaces
                            Do While wordRange.Characters(wordRange.Characters.count).Text = " "
                                wordRange.MoveEnd 1, -1
                            Loop

                            ' Apply red color and yellow highlight to date
                            With wordRange.Font
                                .Color = RGB(255, 0, 0)  ' Red color
                            End With
                            wordRange.HighlightColorIndex = 7  ' Yellow highlight (wdYellow)
                            Debug.Print "Applied red color and yellow highlight to: " & dateVal
                        End If

                        ' Remove bold formatting from the end of the line (after the last character of tixiText)
                        ' This ensures no styling at the end of the line
                        Set wordRange = wordSelection.Range
                        wordRange.MoveStart 1, -(Len(tixiText) + 1)  ' Move back to start of inserted text
                        wordRange.MoveStart 1, Len(tixiText)  ' Move to the end of tixiText
                        wordRange.MoveEnd 1, 0  ' Position at the end
                        wordRange.Font.Bold = False  ' Remove bold from the end position
                        Debug.Print "Removed styling from end of line"
                    Next i
                    On Error GoTo ErrHandler

                    ' If inserting at top, add a line break to separate from existing content
                    If INSERT_TIXI_AT_TOP Then
                        Debug.Print "Adding line break after TIXI entries to separate from existing content"
                        'wordSelection.typeText vbCrLf
                        wdRange.Text = wdRange.Text & vbCrLf
                    End If

                    Call PerfMark("  -> insert + format TIXI lines")
    Debug.Print "Text inserted at cursor position using WordEditor with formatting"
                    ' Save the item to persist the changes from WordEditor to the Outlook item
                    On Error Resume Next
                    olItem.Save
                    On Error GoTo ErrHandler
                    Call PerfMark("  -> olItem.Save")
    Debug.Print "Email item saved after cursor position insertion"
                    textInserted = True
                End If
            End If
        End If
    ' Handle Explorer mode (main Outlook window)
    
'    ElseIf activeWindowType = "Explorer" Then
'        Debug.Print "Explorer mode detected"
'        Set olExplorer = Application.ActiveExplorer
'
'        If Not olExplorer Is Nothing Then
'            Debug.Print "Active Explorer found (main Outlook window)"
'
'            ' Check for inline compose/reply first (ActiveInlineResponse)
'            ' When user is composing a reply inline in the Explorer, Selection.Item(1)
'            ' returns the ORIGINAL received email, not the reply draft.
'            ' ActiveInlineResponse returns the actual reply MailItem being composed.
'            Dim olInlineResponse As Object
'            On Error Resume Next
'            Set olInlineResponse = olExplorer.ActiveInlineResponse
'            On Error GoTo ErrHandler
'
'            If Not olInlineResponse Is Nothing Then
'                Debug.Print "Explorer mode: Inline response detected (composing reply inline)"
'                Set olItem = olInlineResponse
'
'                ' Get the inspector for the inline response to use WordEditor
'                On Error Resume Next
'                Set olInspector = olItem.GetInspector
'                On Error GoTo ErrHandler
'
'                If Not olInspector Is Nothing Then
'                    If olInspector.IsWordMail And olInspector.EditorType = olEditorWord Then
'                        Debug.Print "Inline response: Using WordEditor to insert text"
'                        Dim wordSelectionInline As Object
'                        Dim wordParagraphInline As Object
'                        Set wordSelectionInline = olInspector.WordEditor.Application.Selection
'
'                        ' Move to top of email body if flag is set
'                        If INSERT_TIXI_AT_TOP Then
'                            Debug.Print "INSERT_TIXI_AT_TOP is True - moving to top of email body"
'                            ' Collapse first so we don't replace existing selected content
'                            wordSelectionInline.Collapse 1    ' wdCollapseStart
'                            ' Move cursor to the beginning of the document without extending selection
'                            wordSelectionInline.HomeKey 6, 0  ' wdStory, wdMove
'                        End If
'
'                        ' Get the paragraph containing the cursor
'                        Set wordParagraphInline = wordSelectionInline.Paragraphs(1)
'                        Dim paragraphTextInline As String
'                        paragraphTextInline = wordParagraphInline.Range.Text
'                        Debug.Print "Current paragraph text: [" & paragraphTextInline & "]"
'
'                        Dim paragraphTextWithoutMarkInline As String
'                        If Len(paragraphTextInline) > 0 Then
'                            paragraphTextWithoutMarkInline = Left(paragraphTextInline, Len(paragraphTextInline) - 1)
'                        Else
'                            paragraphTextWithoutMarkInline = ""
'                        End If
'
'                        If INSERT_TIXI_AT_TOP Then
'                            Debug.Print "Inserting TIXI lines at top of email body - no line break before"
'                        ElseIf Len(Trim(paragraphTextWithoutMarkInline)) > 0 Then
'                            Debug.Print "Paragraph has text, inserting new line first"
'                            wordSelectionInline.TypeText vbCrLf
'                        Else
'                            Debug.Print "Paragraph is empty, inserting text directly"
'                        End If
'
'                        ' Insert each entry at cursor position
'                        On Error Resume Next
'                        For i = 0 To UBound(allEntries)
'                            entryParts = Split(allEntries(i), "|")
'                            dateVal = entryParts(0)
'                            staffVal = entryParts(1)
'                            remarkVal = entryParts(2)
'
'                            Dim tixiTextInline As String
'                            If Trim(staffVal) = "" And Trim(remarkVal) = "" Then
'                                tixiTextInline = "TIXI " & dateVal
'                            Else
'                                tixiTextInline = "TIXI " & dateVal & " | " & staffVal
'                                If Trim(remarkVal) <> "" Then
'                                    tixiTextInline = tixiTextInline & " | " & remarkVal
'                                End If
'                            End If
'
'                            wordSelectionInline.TypeText tixiTextInline & vbCrLf
'
'                            ' Apply formatting (bold, 16pt)
'                            Set wordRange = wordSelectionInline.Range
'                            wordRange.MoveStart 1, -(Len(tixiTextInline) + 1)
'                            wordRange.MoveEnd 1, -1
'                            With wordRange.Font
'                                .Bold = True
'                                .Size = 16
'                            End With
'
'                            ' Highlight date portion in yellow with red color
'                            Dim dateStartPosInline As Integer
'                            dateStartPosInline = InStr(tixiTextInline, dateVal)
'                            If dateStartPosInline > 0 Then
'                                Set wordRange = wordSelectionInline.Range
'                                wordRange.MoveStart 1, -(Len(tixiTextInline) + 1)
'                                wordRange.MoveStart 1, dateStartPosInline - 1
'                                wordRange.MoveEnd 1, -(Len(tixiTextInline) - dateStartPosInline - Len(dateVal) + 1)
'                                Do While wordRange.Characters(wordRange.Characters.count).Text = " "
'                                    wordRange.MoveEnd 1, -1
'                                Loop
'                                With wordRange.Font
'                                    .Color = RGB(255, 0, 0)
'                                End With
'                                wordRange.HighlightColorIndex = 7
'                            End If
'
'                            ' Remove bold from end of line
'                            Set wordRange = wordSelectionInline.Range
'                            wordRange.MoveStart 1, -(Len(tixiTextInline) + 1)
'                            wordRange.MoveStart 1, Len(tixiTextInline)
'                            wordRange.MoveEnd 1, 0
'                            wordRange.Font.Bold = False
'                        Next i
'                        On Error GoTo ErrHandler
'
'                        ' If inserting at top, add a line break to separate from existing content
'                        If INSERT_TIXI_AT_TOP Then
'                            Debug.Print "Adding line break after TIXI entries to separate from existing content"
'                            wordSelectionInline.TypeText vbCrLf
'                        End If
'
'                        Debug.Print "Text inserted into inline response using WordEditor"
'                        On Error Resume Next
'                        olItem.Save
'                        On Error GoTo ErrHandler
'                        Debug.Print "Inline response saved after text insertion"
'                        textInserted = True
'                    End If
'                End If
'            Else
'                Debug.Print "Explorer mode: No inline response - checking selection"
'                Set olSelection = olExplorer.Selection
'
'                If olSelection.count > 0 Then
'                    Set olItem = olSelection.item(1)
'
'                    If Not olItem Is Nothing And olItem.Class = olMail Then
'                        Debug.Print "Explorer mode: Email item found from selection"
'                        ' For received emails, we need to open them in an Inspector to edit
'                        If olItem.Sent = False Then
'                            Debug.Print "Explorer mode: Email is a draft (unsent)"
'                            textInserted = True
'                        Else
'                        Debug.Print "Explorer mode: Email is received (sent=true), need to open in Inspector to edit"
'                        ' Open the email in an Inspector window
'                        On Error Resume Next
'                        Set olInspector = olItem.GetInspector
'                        If olInspector Is Nothing Then
'                            olItem.Display
'                            Set olInspector = olItem.GetInspector
'                        End If
'                        On Error GoTo ErrHandler
'
'                        If Not olInspector Is Nothing Then
'                            Debug.Print "Explorer mode: Opened email in Inspector"
'                        Call PerfMark("  -> open Inspector for received mail")
'                            ' Now try to insert at cursor position using WordEditor
'                            On Error Resume Next
'                            If olInspector.IsWordMail And olInspector.EditorType = olEditorWord Then
'                                Debug.Print "Email uses Word editor, inserting text at cursor position"
'                                ' Check if cursor has text on the current line before it
'                                Dim wordSelection2 As Object
'                                Dim wordParagraph2 As Object
'                                Set wordSelection2 = olInspector.WordEditor.Application.Selection
'
'                                ' Move to top of email body if flag is set
'                                If INSERT_TIXI_AT_TOP Then
'                                    Debug.Print "INSERT_TIXI_AT_TOP is True - moving to top of email body"
'                                    ' Collapse first so we don't replace existing selected content
'                                    wordSelection2.Collapse 1    ' wdCollapseStart
'                                    ' Move cursor to the beginning of the document without extending selection
'                                    wordSelection2.HomeKey 6, 0  ' wdStory, wdMove
'                                End If
'
'                                ' Get the paragraph containing the cursor
'                                Set wordParagraph2 = wordSelection2.Paragraphs(1)
'                                Dim paragraphText2 As String
'                                paragraphText2 = wordParagraph2.Range.Text
'                                Debug.Print "Current paragraph text: [" & paragraphText2 & "]"
'                                Debug.Print "Paragraph text length: " & Len(paragraphText2)
'
'                                ' Remove the paragraph mark (last character) and check if there's actual text
'                                Dim paragraphTextWithoutMark2 As String
'                                If Len(paragraphText2) > 0 Then
'                                    paragraphTextWithoutMark2 = Left(paragraphText2, Len(paragraphText2) - 1)
'                                Else
'                                    paragraphTextWithoutMark2 = ""
'                                End If
'                                Debug.Print "Text without paragraph mark: [" & paragraphTextWithoutMark2 & "]"
'                                Debug.Print "Trimmed text length: " & Len(Trim(paragraphTextWithoutMark2))
'
'                                ' If inserting at top, don't add new line first
'                                ' If inserting at cursor, add new line if there's existing text
'                                If INSERT_TIXI_AT_TOP Then
'                                    Debug.Print "Inserting TIXI lines at top of email body - no line break before"
'                                ElseIf Len(Trim(paragraphTextWithoutMark2)) > 0 Then
'                                    Debug.Print "Paragraph has text, inserting new line first"
'                                    wordSelection2.TypeText vbCrLf
'                                Else
'                                    Debug.Print "Paragraph is empty, inserting text directly"
'                                End If
'
'                                ' Insert each entry at cursor position
'                                For i = 0 To UBound(allEntries)
'                                    ' Split the entry data (date|staff|remark)
'                                    entryParts = Split(allEntries(i), "|")
'                                    dateVal = entryParts(0)
'                                    staffVal = entryParts(1)
'                                    remarkVal = entryParts(2)
'
'                                    ' Build text for this entry
'                                    Dim tixiText2 As String
'
'                                    ' Check if both staff and remark are empty
'                                    If Trim(staffVal) = "" And Trim(remarkVal) = "" Then
'                                        ' Simplified format: TIXI R[date] (no separators)
'                                        tixiText2 = "TIXI " & dateVal
'                                        Debug.Print "Added entry " & (i + 1) & " (simplified): " & dateVal
'                                    Else
'                                        ' Full format: TIXI R[date] | [staff] | [remark]
'                                        tixiText2 = "TIXI " & dateVal & " | " & staffVal
'
'                                        ' Only add the final separator and remark if remark is not empty
'                                        If Trim(remarkVal) <> "" Then
'                                            tixiText2 = tixiText2 & " | " & remarkVal
'                                        End If
'
'                                        Debug.Print "Added entry " & (i + 1) & ": " & dateVal & " | " & staffVal & " | " & remarkVal
'                                    End If
'
'                                    ' Insert text at cursor position
'                                    wordSelection2.TypeText tixiText2 & vbCrLf
'
'                                    ' Apply formatting to the entire line (make it bold and 16pt)
'                                    Set wordRange = wordSelection2.Range
'                                    wordRange.MoveStart 1, -(Len(tixiText2) + 1)  ' Move back to start of inserted text
'                                    wordRange.MoveEnd 1, -1  ' Exclude the line break
'
'                                    ' Make the entire line bold and 16pt font size
'                                    With wordRange.Font
'                                        .Bold = True
'                                        .Size = 16
'                                    End With
'                                    Debug.Print "Applied bold and 16pt formatting to: " & tixiText2
'
'                                    ' Now highlight just the date portion in yellow
'                                    Dim dateStartPos2 As Integer
'                                    dateStartPos2 = InStr(tixiText2, dateVal)
'
'                                    If dateStartPos2 > 0 Then
'                                        ' Create a range for just the date portion (dateVal)
'                                        Set wordRange = wordSelection2.Range
'                                        wordRange.MoveStart 1, -(Len(tixiText2) + 1)  ' Move back to start of inserted text
'                                        wordRange.MoveStart 1, dateStartPos2 - 1  ' Move to start of dateVal
'                                        wordRange.MoveEnd 1, -(Len(tixiText2) - dateStartPos2 - Len(dateVal) + 1)  ' Move to end of dateVal
'
'                                        ' Trim the range to exclude any trailing spaces
'                                        Do While wordRange.Characters(wordRange.Characters.count).Text = " "
'                                            wordRange.MoveEnd 1, -1
'                                        Loop
'
'                                        ' Apply red color and yellow highlight to date
'                                        With wordRange.Font
'                                            .Color = RGB(255, 0, 0)  ' Red color
'                                        End With
'                                        wordRange.HighlightColorIndex = 7  ' Yellow highlight (wdYellow)
'                                        Debug.Print "Applied red color and yellow highlight to: " & dateVal
'                                    End If
'
'                                    ' Remove bold formatting from the end of the line
'                                    Set wordRange = wordSelection2.Range
'                                    wordRange.MoveStart 1, -(Len(tixiText2) + 1)  ' Move back to start of inserted text
'                                    wordRange.MoveStart 1, Len(tixiText2)  ' Move to the end of tixiText2
'                                    wordRange.MoveEnd 1, 0  ' Position at the end
'                                    wordRange.Font.Bold = False  ' Remove bold from the end position
'                                    Debug.Print "Removed styling from end of line"
'                                Next i
'                                On Error GoTo ErrHandler
'
'                                ' If inserting at top, add a line break to separate from existing content
'                                If INSERT_TIXI_AT_TOP Then
'                                    Debug.Print "Adding line break after TIXI entries to separate from existing content"
'                                    wordSelection2.TypeText vbCrLf
'                                End If
'
'                                Debug.Print "Text inserted at cursor position using WordEditor with formatting"
'                                ' Save the item to persist the changes from WordEditor to the Outlook item
'                                On Error Resume Next
'                                olItem.Save
'                                On Error GoTo ErrHandler
'                                Debug.Print "Email item saved after cursor position insertion"
'                                textInserted = True
'                            End If
'                            On Error GoTo ErrHandler
'                        Else
'                            Debug.Print "ERROR: Could not open email in Inspector"
'                            Exit Sub
'                        End If
'                    End If
'                End If
'                Else
'                    Debug.Print "ERROR: No email selected in Explorer"
'                    Exit Sub
'                End If
'            End If  ' End of inline response If/Else branch
'        Else
'            Debug.Print "ERROR: No Explorer window found"
'            Exit Sub
'        End If
    Else
        Debug.Print "ERROR: Active window is neither Inspector nor Explorer"
        Exit Sub
    End If

    ' Handle CC reminder address
    If Not olItem Is Nothing Then
        Debug.Print "HandleCC: olItem.Subject = " & olItem.Subject
        Debug.Print "HandleCC: olItem.Sent = " & olItem.Sent
        Debug.Print "HandleCC: olItem.Class = " & olItem.Class
        Call HandleCCReminderAddress(olItem)
    Else
        Debug.Print "HandleCC: olItem is Nothing - SKIPPING CC handling"
    End If

    Debug.Print "=== AddAllEntriesToCurrentEmail COMPLETED successfully ==="
    Exit Sub

ErrHandler:
    Debug.Print "Error in AddAllEntriesToCurrentEmail: " & Err.Description
    ' Only show error if it's a real error, not a false positive
    If Err.Number <> 0 Then
        MsgBox "Error: " & Err.Description, vbCritical, "Email Editing Error"
        Unload Me
    End If
End Sub

' Handle CC reminder address - remove old addresses and add new reminderbot address
Private Sub HandleCCReminderAddress(olItem As Object)
    Dim newCCAddress As String
    Dim oldReminderAddresses() As String
    Dim i As Integer
    Dim recipient As Outlook.recipient
    Dim newRecipient As Outlook.recipient
    Dim ccExists As Boolean
    Dim addressToCheck As String
    Dim j As Integer

    On Error GoTo ErrHandler

    Debug.Print "=== HandleCCReminderAddress STARTED ==="

    ' Define the new reminder address
    newCCAddress = "reminderbot@longshore.com.hk"

    ' Define old reminder addresses to remove
    oldReminderAddresses = Split("remindert@longshore.com.hk,reminder@longshore.com.hk", ",")

    ' Step 1: Remove old reminder addresses from CC and BCC
    ' COMMENTED OUT - Preserving old reminder addresses for now
    'Debug.Print "Checking for old reminder addresses to remove..."
    'For i = olItem.Recipients.Count To 1 Step -1
    '    Set recipient = olItem.Recipients.Item(i)
    '
    '    ' Check if this is a CC or BCC recipient
    '    If recipient.Type = olCC Or recipient.Type = olBCC Then
    '        addressToCheck = LCase(Trim(recipient.Address))
    '
    '        ' Check if this recipient matches any old reminder address
    '        For j = 0 To UBound(oldReminderAddresses)
    '            If InStr(1, addressToCheck, LCase(Trim(oldReminderAddresses(j))), vbTextCompare) > 0 Then
    '                Debug.Print "Removing old reminder address: " & recipient.Address & " (Type: " & recipient.Type & ")"
    '                olItem.Recipients.Remove i
    '                Exit For
    '            End If
    '        Next j
    '    End If
    'Next i

    ' Step 2: Check if reminderbot already exists in CC
    Debug.Print "Checking if " & newCCAddress & " exists in CC..."
    ccExists = False

    For i = 1 To olItem.recipients.count
        Set recipient = olItem.recipients.item(i)
        If recipient.Type = olCC Then
            ' Check if this CC recipient is reminderbot
            If InStr(1, recipient.Address, newCCAddress, vbTextCompare) > 0 Then
                ccExists = True
                Debug.Print newCCAddress & " already exists in CC field - skipping"
                Exit For
            End If
        End If
    Next i

    ' Step 3: Add reminderbot to CC if not found
    If Not ccExists Then
        Debug.Print newCCAddress & " NOT found in CC - adding it"

        ' Add reminderbot using Recipients.Add with Type = olCC
        Set newRecipient = olItem.recipients.Add(newCCAddress)
        newRecipient.Type = olCC

        ' Resolve the recipient to ensure it's properly formatted
        If newRecipient.Resolve Then
            Debug.Print "Added and resolved " & newCCAddress & " to CC field"
        Else
            Debug.Print "Added " & newCCAddress & " to CC field (not resolved)"
        End If

        Debug.Print "New CC field: " & olItem.CC

        ' Save the item to persist the CC field changes
        On Error Resume Next
        olItem.Save
        If Err.Number <> 0 Then
            Debug.Print "Warning: Could not save after adding CC: " & Err.Description
            Err.Clear
        Else
            Debug.Print "Email item saved after adding CC recipient"
        End If
        On Error GoTo ErrHandler
    End If

    Debug.Print "=== HandleCCReminderAddress COMPLETED ==="
    Exit Sub

ErrHandler:
    Debug.Print "Error in HandleCCReminderAddress: " & Err.Description
End Sub


Private Sub Save_all_Click(L_Count)
    Dim tbDate As Control, tbStaff As Control, tbRemark As Control
    Dim cleanedDate As String
    Dim staffValue As String

    Set tbDate = Me.Controls("Rdate_" & L_Count)
    Set tbStaff = Me.Controls("Staff_" & L_Count)
    Set tbRemark = Me.Controls("Remark_" & L_Count)

    cleanedDate = CleanDateString(tbDate.Value)

    If cleanedDate = "" Then
        R_rec_A(1, L_Count) = ""                                   ' 沒填日期 → 不存
    Else
        R_rec_A(1, L_Count) = "R" & cleanedDate                    ' 前面加 R
    End If

    staffValue = Nz(tbStaff.Value, "")
    R_rec_A(2, L_Count) = staffValue                              ' 人員

    ' NOTE: staff history is NOT saved here.  SaveAllStaffToHistory runs once at
    ' the end of CommandButton1_Click and covers every row — including rows with
    ' no valid date, which this path never reaches.  Saving here as well meant
    ' every name was written to the registry twice.

    R_rec_A(3, L_Count) = Nz(tbRemark.Value, "")                   ' 備註
    R_rec_A(4, L_Count) = L_Count

End Sub


Sub ReadFirstLineOfEmail()
    Debug.Print "=== ReadFirstLineOfEmail STARTED ==="
    ' This function is optional - it just reads the first line for debugging
    ' If it fails, we continue anyway since it's not critical

    Dim olItem As Object
    Dim olMail As Outlook.MailItem
    Dim emailBody As String
    Dim firstLine As String
    Dim olExplorer As Outlook.Explorer
    Dim olSelection As Outlook.Selection

    On Error Resume Next

    ' Try to get explorer, but don't block if Outlook is busy
    Set olExplorer = Application.ActiveExplorer
    If olExplorer Is Nothing Then
        Debug.Print "ReadFirstLineOfEmail: No active Outlook window found - continuing anyway"
        Exit Sub
    End If

    Set olSelection = olExplorer.Selection
    If olSelection.count = 0 Then
        Debug.Print "ReadFirstLineOfEmail: No email selected - continuing anyway"
        Exit Sub
    End If

    Set olItem = olSelection.item(1)

    If TypeOf olItem Is MailItem Then
        Set olMail = olItem
        ' Get email body text
        emailBody = olMail.body
        ' Extract first line of email
        If Len(emailBody) > 0 Then
            firstLine = Split(emailBody, vbCrLf)(0)
            Debug.Print "First line: " & firstLine
        Else
            Debug.Print "Email body is empty"
        End If
    Else
        Debug.Print "ReadFirstLineOfEmail: Selected item is not a mail item - continuing anyway"
    End If

    On Error GoTo 0
    Debug.Print "=== ReadFirstLineOfEmail COMPLETED ==="
End Sub

'Sub InsertText(Ins_Text)
'
'Dim sText As String
'Dim wordSelection As Object
'Dim wordParagraph As Object
'Dim paragraphText As String
'Dim paragraphTextWithoutMark As String
'
''sText = "Text to insert"
'sText = Ins_Text
'
'On Error GoTo ErrHandler
'
'    If TypeName(ActiveWindow) = "Inspector" Then
'        If ActiveInspector.IsWordMail And ActiveInspector.EditorType = olEditorWord Then
'            ' Get the Word editor selection
'            Set wordSelection = ActiveInspector.WordEditor.Application.Selection
'
'            ' Get the paragraph containing the cursor
'            Set wordParagraph = wordSelection.Paragraphs(1)
'            paragraphText = wordParagraph.Range.Text
'            Debug.Print "Current paragraph text: [" & paragraphText & "]"
'            Debug.Print "Paragraph text length: " & Len(paragraphText)
'
'            ' Remove the paragraph mark (last character) and check if there's actual text
'            If Len(paragraphText) > 0 Then
'                paragraphTextWithoutMark = Left(paragraphText, Len(paragraphText) - 1)
'            Else
'                paragraphTextWithoutMark = ""
'            End If
'            Debug.Print "Text without paragraph mark: [" & paragraphTextWithoutMark & "]"
'            Debug.Print "Trimmed text length: " & Len(Trim(paragraphTextWithoutMark))
'
'            ' If there's non-whitespace text in the paragraph (excluding the paragraph mark), create a new line first
'            If Len(Trim(paragraphTextWithoutMark)) > 0 Then
'                Debug.Print "Paragraph has text, inserting new line first"
'                wordSelection.TypeText vbCrLf
'            Else
'                Debug.Print "Paragraph is empty, inserting text directly"
'            End If
'
'            ' Insert text at cursor position
'            wordSelection.TypeText sText & vbCrLf
'            Debug.Print "Text inserted at cursor position using WordEditor"
'        End If
'    End If
'
'    Exit Sub
'
'ErrHandler:
'Beep
'Debug.Print "ERROR in InsertText: " & Err.Description
'
'End Sub


