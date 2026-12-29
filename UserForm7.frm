VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm7 
   Caption         =   "Please Iuput  Month/Day AND Remarks"
   ClientHeight    =   9408.001
   ClientLeft      =   84
   ClientTop       =   360
   ClientWidth     =   16380
   OleObjectBlob   =   "UserForm7.frx":0000
   StartUpPosition =   1  '©ÒÄÝµøµ¡¤¤¥¡
End
Attribute VB_Name = "UserForm7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'Option Explicit
'Start to add global lock on 20261005
'Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
'Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
Private Const GWLP_HWNDPARENT As Long = -8

' ============================================================================
' GDI API DECLARATIONS FOR IN-MEMORY COLORFUL CALENDAR ICON (64-BIT OFFICE 2010-2024)
' ============================================================================
Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Type PICTDESC_BMP
    Size As Long
    Type As Long
    hBmp As LongPtr
    hPal As LongPtr
End Type

Private Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

Private Declare PtrSafe Function CreateDIBSection Lib "gdi32" (ByVal hdc As LongPtr, ByRef pbmi As BITMAPINFOHEADER, ByVal iUsage As Long, ByRef ppvBits As LongPtr, ByVal hSection As LongPtr, ByVal dwOffset As Long) As LongPtr
Private Declare PtrSafe Function OleCreatePictureIndirect Lib "oleaut32" (ByRef pPictDesc As PICTDESC_BMP, ByRef riid As GUID, ByVal fOwn As Long, ByRef ppvObj As IPicture) As Long
Private Declare PtrSafe Sub RtlMoveMemory Lib "kernel32" (ByVal Destination As LongPtr, ByRef Source As Any, ByVal Length As LongPtr)

' To chase which email window to open this form
Public TargetMailCaption As String

Public m_foundReply As Boolean
Public m_TargetMail As Outlook.MailItem

' --- Merged: Office 2010-2024 Draft Close Watcher ---
Private WithEvents m_WatchedMail As Outlook.MailItem
Attribute m_WatchedMail.VB_VarHelpID = -1
Private WithEvents m_WatchedInspector As Outlook.inspector
Attribute m_WatchedInspector.VB_VarHelpID = -1
Private WithEvents m_WatchedExplorer As Outlook.explorer
Attribute m_WatchedExplorer.VB_VarHelpID = -1
Private m_IsClosingFromDraft As Boolean
' --- End Merged ---

Public Form_Number_onfocus As String
Public CalendarIsOpen As Boolean

' Variables to track the triggering window context
Public TriggeringInspector As Outlook.inspector
Public TriggeringWindowHandle As LongPtr

Public R_rec_A

Public FormOpenYear As Integer

'Updated on 20261029
' Outlook 2010, 2016 and 2021 all share the same object model for form/window
' attachment, but the host window class name is version-sensitive in some builds.
' Keep compatibility checks explicit so the form works across supported Outlook releases.
Private Const OUTLOOK_2010_MAJOR_VERSION As Long = 14
Private Const OUTLOOK_2016_MAJOR_VERSION As Long = 16
Private Const OUTLOOK_2021_MAJOR_VERSION As Long = 18
'End of Updated on 20261029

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
'Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#If Win64 Then
    Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#Else
    Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#End If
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
' synchronously ï¿½X it was a measurable part of the delay.
'
' Set to True while diagnosing a problem.  Section markers, results and errors
' are logged unconditionally either way, so normal troubleshooting still works
' with this off.
' (DebugLog itself is defined further down ï¿½X VBA requires every module-level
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
Private WithEvents mDeletePersonButton As MSForms.CommandButton
Attribute mDeletePersonButton.VB_VarHelpID = -1
Private mRdateHandlers As Collection
Private mRemarkContextMenuHandlers As Collection
Private mCalBtnHandlers As Collection

' Cached primary account sender name (e.g., extracted from "ABC (DEF)" ï¿½ï¿½ "DEF")
Private gSenderName As String

' API Lock, lock the form window to draft email window
Public Sub AttachToMailWindow()

    Dim formHWnd As LongPtr, mailHWnd As LongPtr

    If client.m_UsingInlineReply Then Exit Sub

    formHWnd = FindWindow("ThunderDFrame", Me.Caption)
    mailHWnd = FindWindow("rctrl_renwnd32", Me.TargetMailCaption)

    If formHWnd <> 0 And mailHWnd <> 0 Then
        SetWindowLongPtr formHWnd, GWLP_HWNDPARENT, mailHWnd
    End If
End Sub

' API Lock, lock the form window to draft email window.
' Outlook 2010/2016/2021 all use the same message window APIs, but the parent
' child-window class can vary slightly across builds. Try the known Outlook
' classes in order and gracefully fall back if one is not present.
Private Function GetOutlookMajorVersion() As Long
    On Error Resume Next
    GetOutlookMajorVersion = CLng(Split(Application.Version, ".")(0))
    If Err.Number <> 0 Then GetOutlookMajorVersion = 0
    On Error GoTo 0
End Function

' Verbose trace ï¿½X silent unless VERBOSE_LOGGING is True.  Section markers,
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
    
    ' 1. Normalize Null, Empty, and Error values to an empty string.
    If IsNull(raw) Or IsError(raw) Then
        CleanDateString = ""
        Exit Function
    End If
    
    s = CStr(raw)                          ' Convert to String
    s = Trim(s)
    
    ' 2. Normalize full-width characters from Chinese IMEs using ChrW() to prevent codepage corruption
    s = Replace(s, ChrW(&HFF32), "R")      ' Full-width uppercase R
    s = Replace(s, ChrW(&HFF52), "R")      ' Full-width lowercase r
    s = Replace(s, ChrW(&HFF0F), "/")      ' Full-width slash
    s = Replace(s, ChrW(&HFF0D), "/")      ' Full-width hyphen/minus
    s = Replace(s, ChrW(&HFF1A), ":")      ' Full-width colon
    s = Replace(s, ChrW(&H3000), " ")      ' Full-width ideographic space

    ' Convert full-width digits (0-9) to half-width ASCII digits
    Dim dIdx As Integer
    For dIdx = 0 To 9
        s = Replace(s, ChrW(&HFF10 + dIdx), CStr(dIdx))
    Next dIdx
    
    ' 3. Remove a leading R or r (case-insensitive).
    If Left(UCase(s), 1) = "R" Then
        s = Mid(s, 2)
    End If
    
    CleanDateString = Trim(s)
End Function

' Function to check if an email editing window is available
Public Function IsEmailEditingWindowAvailable() As Boolean
    Dim olInspector As Outlook.inspector
    'Dim olExplorer As Outlook.Explorer
    'Dim olSelection As Outlook.Selection
    'Dim activeWindowType As String

    On Error Resume Next
    IsEmailEditingWindowAvailable = False ' Default return value

    If client.m_UsingInlineReply Then
        If Not client.m_email Is Nothing Then
            If Not client.m_InlineWordEditor Is Nothing Then
                IsEmailEditingWindowAvailable = True
            End If
        End If
        Exit Function
    End If

    ' Determine which window is active
    'activeWindowType = TypeName(Application.ActiveWindow)
    'Debug.Print "IsEmailEditingWindowAvailable: Active window type: " & activeWindowType

    If Not client.m_email Is Nothing Then
        Me.m_foundReply = True
        Set olInspector = client.m_email.GetInspector
    Else
        'Find the target email window and set it active on 20261005
        'Dim foundReply As Boolean
        Dim ojbInspectors As Outlook.Inspectors
        
        Set ojbInspectors = Application.Inspectors
        'foundReply = False
        Me.m_foundReply = False
        
        ' Loop through each open window
        For Each objInspector In ojbInspectors
                 
            ' Check if it is a reply email window by matching caption
            If objInspector.Caption = m_CurrentOwnerCaption Then
                    
                ' Bring the target reply window to the front
                Set olInspector = objInspector
                Set targetMail = olInspector.CurrentItem
                'objInspector.Activite
                    
                'MsgBox "Found and activated reply window: " & oItem.Subject, vbInformation
                'foundReply = True
                Me.m_foundReply = True
                Exit For ' Stop looping once the reply window is found
            End If
        Next objInspector
    End If
    'If Not foundReply Then
    '    MsgBox "No active reply email window was found.", vbExclamation
    'End If
    
    'End of Find the target email window and set it active on 20261005
    
    ' Handle Inspector mode (email editing window)
    'If activeWindowType = "Inspector" Then
    'If foundReply = True Then
    If Me.m_foundReply = True Then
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

'' ============================================================================
'' DRAFT CLOSE WATCHER (OFFICE 2010 - 2024 COMPATIBLE)
'' ============================================================================
'
'' Called by client.Rdate_Reg before ShowWithContext
'Public Sub AttachDraftWatcher(ByVal targetMail As Outlook.MailItem, _
'                              ByVal targetInspector As Outlook.inspector, _
'                              ByVal targetExplorer As Outlook.explorer)
'    m_IsClosingFromDraft = False
'    Set m_WatchedMail = targetMail
'    Set m_WatchedInspector = targetInspector
'    Set m_WatchedExplorer = targetExplorer
'End Sub
'
'Private Sub DetachDraftWatcher()
'    Set m_WatchedMail = Nothing
'    Set m_WatchedInspector = Nothing
'    Set m_WatchedExplorer = Nothing
'End Sub
'
'Private Sub CloseBecauseDraftClosed()
'    On Error Resume Next
'    If m_IsClosingFromDraft Then Exit Sub
'    m_IsClosingFromDraft = True
'
'    Debug.Print "CloseBecauseDraftClosed: Target draft closed/dismissed - unloading UserForm7"
'    DetachDraftWatcher
'    Unload CalPickerForm
'    client.ReleaseGlobalLock
'    Set client.m_ActiveForm = Nothing
'    Unload Me
'    On Error GoTo 0
'End Sub
'
'' Fires in Outlook 2010-2024 when draft window closes, sends, or inline reply is discarded/sent
'Private Sub m_WatchedMail_Close(Cancel As Boolean)
'    CloseBecauseDraftClosed
'End Sub
'
'' Fires in Outlook 2010-2024 when a standalone Inspector window closes
'Private Sub m_WatchedInspector_Close()
'    CloseBecauseDraftClosed
'End Sub
'
'' Fires in Outlook 2010-2024 when user switches emails in the Reading Pane list
'Private Sub m_WatchedExplorer_SelectionChange()
'    CheckInlineReplyStillOpen
'End Sub
'
'' Fires in Outlook 2010-2024 when user switches mail folders
'Private Sub m_WatchedExplorer_FolderSwitch()
'    CheckInlineReplyStillOpen
'End Sub
'
'' Fires in Outlook 2010-2024 if user closes the main Outlook Explorer window
'Private Sub m_WatchedExplorer_Close()
'    CloseBecauseDraftClosed
'End Sub
'
'' Uses late binding (As Object) so Outlook 2010 compiles cleanly without type-library errors
'Private Sub CheckInlineReplyStillOpen()
'    On Error Resume Next
'    If Not client.m_UsingInlineReply Then Exit Sub
'    If m_WatchedExplorer Is Nothing Then
'        CloseBecauseDraftClosed
'        Exit Sub
'    End If
'
'    Dim expLate As Object
'    Set expLate = m_WatchedExplorer
'    If expLate.ActiveInlineResponse Is Nothing Then
'        CloseBecauseDraftClosed
'    End If
'    On Error GoTo 0
'End Sub

' ============================================================================
' DRAFT CLOSE WATCHER (OUTLOOK 2013 - 2024 / CLASSIC 365)
' ============================================================================

' Called by client.Rdate_Reg before ShowWithContext
Public Sub AttachDraftWatcher(ByVal targetMail As Outlook.MailItem, _
                              ByVal targetInspector As Outlook.inspector, _
                              ByVal targetExplorer As Outlook.explorer)
    m_IsClosingFromDraft = False
    Set m_WatchedMail = targetMail
    Set m_WatchedInspector = targetInspector
    Set m_WatchedExplorer = targetExplorer
End Sub

Private Sub DetachDraftWatcher()
    Set m_WatchedMail = Nothing
    Set m_WatchedInspector = Nothing
    Set m_WatchedExplorer = Nothing
End Sub

Private Sub CloseBecauseDraftClosed()
    On Error Resume Next
    If m_IsClosingFromDraft Then Exit Sub
    m_IsClosingFromDraft = True

    Debug.Print "CloseBecauseDraftClosed: Target draft closed/dismissed - unloading UserForm7"
    DetachDraftWatcher
    Unload CalPickerForm
    client.ReleaseGlobalLock
    Set client.m_ActiveForm = Nothing
    Unload Me
    On Error GoTo 0
End Sub

' Fires when draft window closes, sends, or inline reply is discarded/sent
Private Sub m_WatchedMail_Close(Cancel As Boolean)
    CloseBecauseDraftClosed
End Sub

' Fires when a standalone Inspector window closes
Private Sub m_WatchedInspector_Close()
    CloseBecauseDraftClosed
End Sub

' Fires immediately when a Reading Pane reply is discarded, sent, or popped out
Private Sub m_WatchedExplorer_InlineResponseClose()
    CloseBecauseDraftClosed
End Sub

' Backup check when switching emails in the Reading Pane list
Private Sub m_WatchedExplorer_SelectionChange()
    On Error Resume Next
    If client.m_UsingInlineReply Then
        If m_WatchedExplorer Is Nothing Then
            CloseBecauseDraftClosed
        ElseIf m_WatchedExplorer.ActiveInlineResponse Is Nothing Then
            CloseBecauseDraftClosed
        End If
    End If
    On Error GoTo 0
End Sub

' Fires if user closes the main Outlook Explorer window
Private Sub m_WatchedExplorer_Close()
    CloseBecauseDraftClosed
End Sub

' Public function to capture the triggering context and show the form
Public Sub ShowWithContext()
    Debug.Print "=== ShowWithContext STARTED ==="
    On Error GoTo ErrHandler

    ' Capture the current context (don't show error message here - let CommandButton1_Click handle it)
    Dim olInspector As Outlook.inspector

    ' Show the form (validation will happen when user clicks the button)
    Me.Show vbModeless

    If client.m_UsingInlineReply Then
        Set TriggeringInspector = Nothing
        TriggeringWindowHandle = 0
        Debug.Print "ShowWithContext: Using Reading Pane inline reply"
    ElseIf Not client.m_email Is Nothing Then
        Set TriggeringInspector = client.m_email.GetInspector
        TriggeringWindowHandle = GetInspectorWindowHandle(TriggeringInspector)
    End If

    Call AttachToMailWindow
    Debug.Print "ShowWithContext: Form shown successfully"

    Exit Sub

ErrHandler:
    Debug.Print "ShowWithContext: Error occurred: " & Err.Description
    client.ReleaseGlobalLock
    MsgBox "Error opening reminder form: " & Err.Description, vbCritical, "Error"
End Sub

Private Sub btnDelStaff_Click()
    On Error GoTo ErrHandler
    StaffHistoryDeleteForm.Show vbModal
    Call RefreshStaffHistoryLists("")
    Exit Sub
ErrHandler:
    MsgBox "Could not open the staff history manager: " & Err.Description, vbExclamation, "Staff History"
End Sub

Private Sub UserForm_Initialize()
    
    Debug.Print "=== UserForm7_Initialize TRIGGERED ==="
    ' Build stamp: proves WHICH code is actually running.  A test log without this
    ' line means the machine is on an older build and the test proves nothing.
    Debug.Print "Userform7 build: 2026-08-06 two-tier staff autocomplete"

    'found email default value = false
    Me.m_foundReply = False
    
    FormOpenYear = Year(Date)
    Debug.Print "FormOpenYear: " & FormOpenYear
    
    'Update form header text
    Me.Caption = "Reminder (" & client.m_version & ") - " & m_CurrentOwnerCaption
    Call InitializeRemarkContextMenuHandlers
    ' Initialize clickable calendar icons on Rdate_1..10
    Call InitRdateCalendarIcons
    Load CalPickerForm
    On Error Resume Next
    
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
    On Error GoTo 0
    Debug.Print "=== UserForm7_Initialize END ==="
End Sub

Private Sub BuildDeletePersonButton()
    Const OK_BUTTON_SHIFT As Single = 20
    Const CONTROL_MARGIN As Single = 12
    Const BUTTON_GAP As Single = 8
    Const DELETE_BUTTON_WIDTH As Single = 190

    Dim okButton As Control
    Dim remarkField As Control
    Dim remarkHeader As Control
    Dim uiCtrl As Control
    Dim maxOkLeft As Single
    Dim deleteButtonLeft As Single

    On Error GoTo ErrHandler
    Set okButton = Me.Controls("CommandButton1")
    Set remarkField = Me.Controls("Remark_1")

    For Each uiCtrl In Me.Controls
        If TypeName(uiCtrl) = "Label" Then
            If StrComp(Trim$(uiCtrl.Caption), "Remark :", vbTextCompare) = 0 Then
                Set remarkHeader = uiCtrl
            End If
        End If
    Next uiCtrl

    If remarkHeader Is Nothing Then
        Err.Raise vbObjectError + 515, "UserForm7.BuildDeletePersonButton", _
                  "The Remark column heading was not found."
    End If

    remarkHeader.Left = remarkField.Left

    maxOkLeft = Me.InsideWidth - okButton.Width - CONTROL_MARGIN
    If maxOkLeft < CONTROL_MARGIN + DELETE_BUTTON_WIDTH + BUTTON_GAP Then
        Err.Raise vbObjectError + 516, "UserForm7.BuildDeletePersonButton", _
                  "The form is too narrow to fit the history and OK buttons."
    End If

    okButton.Left = okButton.Left + OK_BUTTON_SHIFT
    If okButton.Left > maxOkLeft Then okButton.Left = maxOkLeft
    deleteButtonLeft = okButton.Left - DELETE_BUTTON_WIDTH - BUTTON_GAP
    If deleteButtonLeft < CONTROL_MARGIN Then
        deleteButtonLeft = CONTROL_MARGIN
        okButton.Left = deleteButtonLeft + DELETE_BUTTON_WIDTH + BUTTON_GAP
        If okButton.Left > maxOkLeft Then
            Err.Raise vbObjectError + 517, "UserForm7.BuildDeletePersonButton", _
                      "The history and OK buttons cannot fit on the same row."
        End If
    End If

    Set mDeletePersonButton = Me.Controls.Add("Forms.CommandButton.1", "cmdDeletePerson", True)
    With mDeletePersonButton
        .Caption = "Delete Person History"
        .Width = DELETE_BUTTON_WIDTH
        .Height = okButton.Height
        .Top = okButton.Top
        .Left = deleteButtonLeft
        .TakeFocusOnClick = False
    End With
    Exit Sub

ErrHandler:
    Debug.Print "BuildDeletePersonButton: " & Err.Description
    MsgBox "Could not create the Delete Person History button: " & Err.Description, vbExclamation, "Staff History"
End Sub

'Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
'    Debug.Print "=== UserForm7_QueryClose TRIGGERED ==="
'    Set mRemarkContextMenuHandlers = Nothing
'    Set mCalBtnHandlers = Nothing
'    ' Clean up window references when form is closed
'    Set TriggeringInspector = Nothing
'    TriggeringWindowHandle = 0
'    Debug.Print "UserForm7_QueryClose: Cleaned up window references"
'
'    ' updated on 20261030
'    On Error Resume Next
'    Unload CalPickerForm
'    client.ReleaseGlobalLock
'    Set client.m_ActiveForm = Nothing
'    Set mCalBtnHandlers = Nothing
'
'    On Error GoTo 0
'    ' end of updated on 20261030
'End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Debug.Print "=== UserForm7_QueryClose TRIGGERED ==="
    DetachDraftWatcher
    Set mRemarkContextMenuHandlers = Nothing
    Set mCalBtnHandlers = Nothing

    ' Clean up window references when form is closed
    Set TriggeringInspector = Nothing
    TriggeringWindowHandle = 0
    Debug.Print "UserForm7_QueryClose: Cleaned up window references"

    ' updated on 20261030
    On Error Resume Next
    Unload CalPickerForm
    client.ReleaseGlobalLock
    Set client.m_ActiveForm = Nothing
    On Error GoTo 0
    ' end of updated on 20261030
End Sub

Private Sub UserForm_Terminate()
    On Error Resume Next
    DetachDraftWatcher
    client.ReleaseGlobalLock
    Set client.m_ActiveForm = Nothing
    On Error GoTo 0
End Sub


' Checks whether lines(idx) marks the start of quoted reply/forward history.
' Matches the (lines() As String, ByVal idx As Long) signature used by ReadTIXIEntriesFromEmail.
' Uses ChrW() Unicode sequences for Chinese headers to prevent codepage corruption.
Private Function IsQuotedHistoryStart(ByRef lines() As String, ByVal idx As Long) As Boolean
    Dim lineTrim As String
    Dim lowerLine As String
    Dim lookAhead As Long
    Dim nextLine As String
    Dim hasSent As Boolean
    Dim hasSubject As Boolean

    IsQuotedHistoryStart = False
    If idx < LBound(lines) Or idx > UBound(lines) Then Exit Function

    lineTrim = Trim$(Replace(Replace(lines(idx), vbCr, ""), vbLf, ""))
    If Len(lineTrim) = 0 Then Exit Function

    ' Normalize full-width colons and ideographic spaces from Chinese IMEs
    lineTrim = Replace(lineTrim, ChrW(&HFF1A), ":")
    lineTrim = Replace(lineTrim, ChrW(&H3000), " ")
    lowerLine = LCase$(lineTrim)

    ' 1. Standard English reply/forward dividers and headers
    If Left$(lowerLine, 5) = "from:" Or _
       Left$(lowerLine, 5) = "sent:" Or _
       Left$(lowerLine, 8) = "subject:" Or _
       Left$(lineTrim, 1) = ">" Or _
       InStr(1, lowerLine, "-----original message-----", vbTextCompare) > 0 Or _
       InStr(1, lowerLine, "-----forwarded message-----", vbTextCompare) > 0 Or _
       InStr(1, lowerLine, "________________________________", vbTextCompare) > 0 Then
        IsQuotedHistoryStart = True
        Exit Function
    End If

    ' 2. Traditional & Simplified Chinese Outlook reply headers via ChrW()
    Dim hdrSenderTrad As String, hdrSenderSimp As String
    Dim hdrSentTrad As String, hdrSentSimp As String
    Dim hdrSubjTrad As String, hdrSubjSimp As String

    hdrSenderTrad = ChrW(&H5BC4) & ChrW(&H4EF6) & ChrW(&H8005) & ":"              ' Traditional: Sender:
    hdrSenderSimp = ChrW(&H767C) & ChrW(&H4EF6) & ChrW(&H4EBA) & ":"              ' Simplified/HK: Sender:
    hdrSentTrad = ChrW(&H5BC4) & ChrW(&H4EF6) & ChrW(&H65E5) & ChrW(&H671F) & ":"  ' Traditional: Sent Date:
    hdrSentSimp = ChrW(&H50B3) & ChrW(&H9001) & ChrW(&H65E5) & ChrW(&H671F) & ":"  ' Simplified/HK: Sent Date:
    hdrSubjTrad = ChrW(&H4E3B) & ChrW(&H65E8) & ":"                                ' Traditional: Subject:
    hdrSubjSimp = ChrW(&H4E3B) & ChrW(&H984C) & ":"                                ' Simplified: Subject:

    ' Direct match on Sent Date or Subject header line
    If Left$(lineTrim, Len(hdrSentTrad)) = hdrSentTrad Or _
       Left$(lineTrim, Len(hdrSentSimp)) = hdrSentSimp Or _
       Left$(lineTrim, Len(hdrSubjTrad)) = hdrSubjTrad Or _
       Left$(lineTrim, Len(hdrSubjSimp)) = hdrSubjSimp Then
        IsQuotedHistoryStart = True
        Exit Function
    End If

    ' Multi-line Outlook header block check when current line starts with Sender:
    If Left$(lineTrim, Len(hdrSenderTrad)) = hdrSenderTrad Or _
       Left$(lineTrim, Len(hdrSenderSimp)) = hdrSenderSimp Then
        For lookAhead = idx + 1 To idx + 6
            If lookAhead > UBound(lines) Then Exit For
            nextLine = Trim$(Replace(Replace(lines(lookAhead), vbCr, ""), vbLf, ""))
            nextLine = Replace(nextLine, ChrW(&HFF1A), ":")
            nextLine = Replace(nextLine, ChrW(&H3000), " ")
            If Left$(nextLine, Len(hdrSentTrad)) = hdrSentTrad Or _
               Left$(nextLine, Len(hdrSentSimp)) = hdrSentSimp Then
                hasSent = True
            End If
            If Left$(nextLine, Len(hdrSubjTrad)) = hdrSubjTrad Or _
               Left$(nextLine, Len(hdrSubjSimp)) = hdrSubjSimp Then
                hasSubject = True
            End If
        Next lookAhead

        If hasSent Or hasSubject Then
            IsQuotedHistoryStart = True
            Exit Function
        End If
    End If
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

    ' First token, delimited by a space or a pipe - whichever comes first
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
    Dim W() As String
    W = Split(rest, " ")
    Dim n As Long, cnt As Long
    cnt = 0
    For n = LBound(W) To UBound(W)
        If Trim(W(n)) <> "" Then cnt = cnt + 1
    Next n

    If cnt <= 2 Then
        staffOut = rest
    Else
        remarkOut = rest
    End If
End Sub

'bug fixed on 20261124
Private Sub ReadTIXIEntriesFromEmail()
    Dim bodyText         As String
    Dim lines()          As String
    Dim i                As Long
    Dim rowNum           As Long
    Dim line             As String
    Dim tixiContent      As String
    Dim tixiRest         As String
    Dim parts()          As String
    Dim dateStr          As String
    Dim staffStr         As String
    Dim remarkStr        As String
    Dim remarkClean      As String
    Dim prefixDisplay    As String
    Dim availPfx()       As String
    Dim p                As Long
    Dim pfx              As String

    On Error Resume Next
    bodyText = ""
    If Not client.m_email Is Nothing Then
        bodyText = client.m_email.body
    End If
    On Error GoTo 0

    If Trim$(bodyText) = "" Then
        Debug.Print "ReadTIXIEntriesFromEmail: no body found"
        Exit Sub
    End If

    ' Normalise line endings and Outlook non-breaking spaces / tabs
    bodyText = Replace(bodyText, vbCrLf, vbLf)
    bodyText = Replace(bodyText, vbCr, vbLf)
    bodyText = Replace(bodyText, Chr$(160), " ")
    bodyText = Replace(bodyText, vbTab, " ")
    lines = Split(bodyText, vbLf)

    availPfx = Split(AVAILABLE_PREFIXES, PREFIX_SEPARATOR)

    rowNum = 1
    For i = 0 To UBound(lines)
        If rowNum > 10 Then Exit For

        line = Trim$(lines(i))

        ' Stop as soon as the quoted history begins -- only the LATEST reply's
        ' TIXI lines belong in the form.
        If IsQuotedHistoryStart(lines, i) Then
            Debug.Print "ReadTIXIEntriesFromEmail: quoted history starts at line " & (i + 1) & " -- stopping"
            Exit For
        End If

        If UCase$(Left$(line, 5)) = "TIXI " Then
            tixiContent = Trim$(Mid$(line, 6))      ' strip "TIXI "

            ' Date: take only the leading R-date TOKEN, never the whole line.
            ' A line with no valid date ("TIXI Done") is skipped entirely.
            dateStr = TixiDateToken(tixiContent, tixiRest)
            If dateStr = "" Then
                Debug.Print "ReadTIXIEntriesFromEmail: skipping line without a valid TIXI date: " & line
                GoTo NextScanLine
            End If
            dateStr = NormalizeTIXIDate(dateStr)

            If dateStr <> "" Then
                staffStr = ""
                remarkStr = ""

                ' Limit Split to 3 parts so any "|" inside the remark text is preserved
                parts = Split(tixiContent, "|", 3)
                If UBound(parts) >= 1 Then
                    ' Modern format: date | staff | remark
                    staffStr = Trim$(parts(1))
                    If UBound(parts) >= 2 Then remarkStr = Trim$(parts(2))
                Else
                    ' Legacy pipe-less format -- everything after the date token
                    Call SplitLegacyRemainder(tixiRest, staffStr, remarkStr)
                End If

                ' Detect known prefix code in remark (case-insensitive); split it off for the combo box
                remarkClean = remarkStr
                prefixDisplay = ""
                For p = 0 To UBound(availPfx)
                    pfx = Trim$(availPfx(p))
                    If pfx <> "" Then
                        If StrComp(Left$(remarkStr, Len(pfx)), pfx, vbTextCompare) = 0 Then
                            remarkClean = Trim$(Mid$(remarkStr, Len(pfx) + 1))
                            Select Case UCase$(pfx)
                                Case "QT-":    prefixDisplay = "Quote"
                                Case "RECAP-": prefixDisplay = "Recap"
                            End Select
                            Exit For
                        End If
                    End If
                Next p

                On Error Resume Next
                Me.Controls("Rdate_" & rowNum).Text = dateStr
                Me.Controls("Rdate_" & rowNum).ForeColor = RGB(0, 0, 0)
                Me.Controls("Staff_" & rowNum).Text = staffStr
                ' Clear/reset combo first, set remark body, then apply prefix if present
                Me.Controls("RemarkPrefix_" & rowNum).Value = ""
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

' Normalise a date string from a TIXI line (M/D, M/D/YY, or M/D/YYYY) -> MM/DD/YYYY.
' Uses the current year when no year is present in the source string.
' If the resulting date is earlier than the current date, rolls the year forward by 1.
Private Function NormalizeTIXIDate(rawDate As String) As String
    Dim cleaned As String
    Dim parts() As String
    Dim m As Long, d As Long, Y As Long
    Dim testDt As Date

    cleaned = Trim$(rawDate)
    If cleaned = "" Then
        NormalizeTIXIDate = ""
        Exit Function
    End If

    If InStr(cleaned, "/") = 0 Or InStr(cleaned, ".") > 0 Then
        NormalizeTIXIDate = cleaned
        Exit Function
    End If

    On Error GoTo InvalidDate
    parts = Split(cleaned, "/")
    If UBound(parts) < 1 Or UBound(parts) > 2 Then GoTo InvalidDate

    m = CLng(Trim$(parts(0)))
    d = CLng(Trim$(parts(1)))

    If UBound(parts) = 2 Then
        ' Reject trailing slash with empty year (e.g. "11/24/")
        If Trim$(parts(2)) = "" Then GoTo InvalidDate

        Y = CLng(Trim$(parts(2)))
        ' Handle 2-digit years including "00" -> 2000; negative years fail Y < 1900 check
        If Y >= 0 And Y < 100 Then
            Y = Y + 2000
        End If
    Else
        Y = Year(Date)
    End If

    If m < 1 Or m > 12 Then GoTo InvalidDate
    If d < 1 Or d > 31 Then GoTo InvalidDate
    If Y < 1900 Or Y > 2100 Then GoTo InvalidDate

    ' Verify real calendar date (catches Feb 30, Apr 31, non-leap Feb 29)
    testDt = DateSerial(Y, m, d)
    If Month(testDt) <> m Or Day(testDt) <> d Or Year(testDt) <> Y Then GoTo InvalidDate

    ' Roll forward to next year if the output date is earlier than today
    If testDt < Date Then
        Y = Y + 1
        If Y > 2100 Then GoTo InvalidDate
        testDt = DateSerial(Y, m, d)
        If Month(testDt) <> m Or Day(testDt) <> d Or Year(testDt) <> Y Then GoTo InvalidDate
    End If

    NormalizeTIXIDate = Format$(m, "00") & "/" & Format$(d, "00") & "/" & CStr(Y)
    Exit Function

InvalidDate:
    NormalizeTIXIDate = cleaned
End Function


' Scan the new-message section (everything before the "-----" thread separator) and
' delete every TIXI line found there, plus the blank separator AppendAllEntries adds.
' TIXI lines are not always at line 1 (blank lines may precede them), so we scan the
' whole section, collect indices, then delete from highest to lowest to avoid index shift.
' Decide whether paragraph text `t` (already extracted, plus the few that follow
' it) begins the quoted history.  Takes plain strings so the caller can supply
' text it has already read -- no COM access here at all.
'
' CRITICAL DETAIL: Outlook builds its reply header with <br> between the fields,
' not <p> or <div>.  Word renders <br> as a LINE break (Chr 11), not a paragraph
' mark, so the whole block arrives as ONE paragraph:
'     "From: Carson <...>|Sent: Mon...|To: ...|Subject: ..."
' An earlier version only looked at the FOLLOWING paragraphs for "Sent:", found
' the body text instead, and never recognised the boundary -- so the clear pass
' walked the entire thread and deleted TIXI lines out of every earlier reply.
' Both layouts are handled: same-paragraph first, then the lookahead.

' Checks whether the current WordEditor paragraph marks the start of quoted reply/forward history.
' Matches the 4-argument signature (cleanText, paras, idx, paraTotal) used by ClearTIXILinesFromEmail.
' Uses ChrW() Unicode sequences for Chinese headers to prevent codepage corruption.
Private Function IsQuotedHistoryText(ByVal cleanText As String, ByRef paras() As String, ByVal idx As Long, ByVal paraTotal As Long) As Boolean
    Dim txt As String
    Dim lowerTxt As String
    Dim lookAhead As Long
    Dim maxIdx As Long
    Dim nextTxt As String
    Dim hasSent As Boolean
    Dim hasSubject As Boolean

    IsQuotedHistoryText = False
    txt = Trim$(cleanText)
    If Len(txt) = 0 Then Exit Function

    ' Normalize full-width colons and ideographic spaces from Chinese IMEs
    txt = Replace(txt, ChrW(&HFF1A), ":")
    txt = Replace(txt, ChrW(&H3000), " ")
    lowerTxt = LCase$(txt)

    ' 1. Standard English reply/forward dividers and headers
    If Left$(lowerTxt, 5) = "from:" Or _
       Left$(lowerTxt, 5) = "sent:" Or _
       Left$(lowerTxt, 8) = "subject:" Or _
       Left$(txt, 1) = ">" Or _
       InStr(1, lowerTxt, "-----original message-----", vbTextCompare) > 0 Or _
       InStr(1, lowerTxt, "-----forwarded message-----", vbTextCompare) > 0 Or _
       InStr(1, lowerTxt, "________________________________", vbTextCompare) > 0 Then
        IsQuotedHistoryText = True
        Exit Function
    End If

    ' 2. Traditional & Simplified Chinese Outlook reply headers via ChrW()
    Dim hdrSenderTrad As String, hdrSenderSimp As String
    Dim hdrSentTrad As String, hdrSentSimp As String
    Dim hdrSubjTrad As String, hdrSubjSimp As String

    hdrSenderTrad = ChrW(&H5BC4) & ChrW(&H4EF6) & ChrW(&H8005) & ":"              ' Traditional: Sender:
    hdrSenderSimp = ChrW(&H767C) & ChrW(&H4EF6) & ChrW(&H4EBA) & ":"              ' Simplified/HK: Sender:
    hdrSentTrad = ChrW(&H5BC4) & ChrW(&H4EF6) & ChrW(&H65E5) & ChrW(&H671F) & ":"  ' Traditional: Sent Date:
    hdrSentSimp = ChrW(&H50B3) & ChrW(&H9001) & ChrW(&H65E5) & ChrW(&H671F) & ":"  ' Simplified/HK: Sent Date:
    hdrSubjTrad = ChrW(&H4E3B) & ChrW(&H65E8) & ":"                                ' Traditional: Subject:
    hdrSubjSimp = ChrW(&H4E3B) & ChrW(&H984C) & ":"                                ' Simplified: Subject:

    ' Direct match on Sent Date or Subject header line
    If Left$(txt, Len(hdrSentTrad)) = hdrSentTrad Or _
       Left$(txt, Len(hdrSentSimp)) = hdrSentSimp Or _
       Left$(txt, Len(hdrSubjTrad)) = hdrSubjTrad Or _
       Left$(txt, Len(hdrSubjSimp)) = hdrSubjSimp Then
        IsQuotedHistoryText = True
        Exit Function
    End If

    ' Multi-line Outlook header block check when current paragraph starts with Sender:
    If Left$(txt, Len(hdrSenderTrad)) = hdrSenderTrad Or _
       Left$(txt, Len(hdrSenderSimp)) = hdrSenderSimp Then
        maxIdx = UBound(paras)
        If paraTotal - 1 < maxIdx Then maxIdx = paraTotal - 1

        For lookAhead = idx + 1 To idx + 6
            If lookAhead > maxIdx Then Exit For
            If lookAhead >= LBound(paras) Then
                nextTxt = Trim$(Replace(Replace(Replace(paras(lookAhead), vbCr, ""), vbLf, ""), Chr(7), ""))
                nextTxt = Replace(nextTxt, ChrW(&HFF1A), ":")
                nextTxt = Replace(nextTxt, ChrW(&H3000), " ")
                If Left$(nextTxt, Len(hdrSentTrad)) = hdrSentTrad Or _
                   Left$(nextTxt, Len(hdrSentSimp)) = hdrSentSimp Then
                    hasSent = True
                End If
                If Left$(nextTxt, Len(hdrSubjTrad)) = hdrSubjTrad Or _
                   Left$(nextTxt, Len(hdrSubjSimp)) = hdrSubjSimp Then
                    hasSubject = True
                End If
            End If
        Next lookAhead

        If hasSent Or hasSubject Then
            IsQuotedHistoryText = True
            Exit Function
        End If
    End If
End Function

Private Sub ClearTIXILinesFromEmail()
    Dim wordDoc          As Object
    Dim olInspector      As Outlook.inspector
    Dim olExplorer       As Outlook.explorer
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

    If client.m_UsingInlineReply Then
        Set wordDoc = client.m_InlineWordEditor
    ElseIf Not client.m_email Is Nothing Then
        'Set olInspector = Application.ActiveInspector
        Set olInspector = client.m_email.GetInspector
        If Not olInspector Is Nothing Then
            If olInspector.IsWordMail And olInspector.EditorType = olEditorWord Then
                Set wordDoc = olInspector.WordEditor
            End If
        End If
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
    ' "-----" separator, which modern Outlook HTML replies do not produce - they
    ' use a border-top divider that appears as a From:/Sent:/To: header block.  So
    ' the scan ran to the end of the message and deleted TIXI lines out of every
    ' earlier reply in the thread, rewriting history the user had not touched.
    ' PERFORMANCE: read the whole body in ONE COM call and scan it in memory.
    ' Reading wordDoc.Paragraphs(i).Range.Text per paragraph is a COM round-trip
    ' each; on a long thread that measured 7172 ms - 94% of the entire OK click.
    ' Content.Text costs one call, and the scan below touches no COM at all.
    Dim docText As String
    Dim paras() As String
    Dim paraTotal As Long

    docText = wordDoc.Content.Text
    ' Word separates paragraphs with Chr(13).  Line breaks from <br> are Chr(11)
    ' and deliberately NOT split on -- they belong to the same paragraph, which is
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
            Debug.Print "ClearTIXILinesFromEmail: quoted history starts at paragraph " & i & " - stopping"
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
    ' (also read from the in-memory array -- still no COM)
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

'' Attach a right-click Copy/Paste menu to every Remark text box.
'Private Sub InitializeRemarkContextMenuHandlers()
'    Dim handler As clsRemarkContextMenu
'    Dim i As Integer
'    Dim errorDescription As String
'
'    On Error GoTo InitializeFailed
'
'    Set mRemarkContextMenuHandlers = New Collection
'    For i = 1 To 10
'        Set handler = New clsRemarkContextMenu
'        handler.Initialize Me.Controls("Remark_" & i)
'        mRemarkContextMenuHandlers.Add handler, "Remark_" & i
'    Next i
'    Exit Sub
'
'InitializeFailed:
'    errorDescription = Err.Description
'    Set mRemarkContextMenuHandlers = Nothing
'    Debug.Print "InitializeRemarkContextMenuHandlers: " & errorDescription
'    MsgBox "Could not enable Remark copy/paste menus: " & errorDescription, _
'           vbExclamation, "Remark"
'End Sub

' Attach a right-click Copy/Paste menu and tooltip to every Remark text box.
Private Sub InitializeRemarkContextMenuHandlers()
    Dim handler As clsRemarkContextMenu
    Dim remarkBox As MSForms.TextBox
    Dim i As Integer
    Dim errorDescription As String

    On Error GoTo InitializeFailed

    Set mRemarkContextMenuHandlers = New Collection
    For i = 1 To 10
        Set remarkBox = Me.Controls("Remark_" & i)
        remarkBox.ControlTipText = "Right Click to select Copy and Paste"
        
        Set handler = New clsRemarkContextMenu
        handler.Initialize remarkBox
        mRemarkContextMenuHandlers.Add handler, "Remark_" & i
    Next i
    Exit Sub

InitializeFailed:
    errorDescription = Err.Description
    Set mRemarkContextMenuHandlers = Nothing
    Debug.Print "InitializeRemarkContextMenuHandlers: " & errorDescription
    MsgBox "Could not enable Remark copy/paste menus: " & errorDescription, _
           vbExclamation, "Remark"
End Sub

' Initialize all RemarkPrefix combo boxes
Private Sub InitializeRemarkPrefixComboBoxes()
    Dim i As Integer
    Dim comboBoxName As String
    Dim comboBox As Control
    Dim prefixOptions As Variant
    Dim j As Integer
    Dim uiCtrl As Control
    Dim prefixHeaderFound As Boolean

    ' Get available prefix options
    prefixOptions = GetPrefixOptions()

    For i = 1 To 10
        comboBoxName = "RemarkPrefix_" & i
        Set comboBox = Nothing
        On Error Resume Next
        Set comboBox = Me.Controls(comboBoxName)
        If Not comboBox Is Nothing Then
            comboBox.Visible = True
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

    For Each uiCtrl In Me.Controls
        If TypeName(uiCtrl) = "Label" Then
            If InStr(1, uiCtrl.Caption, "Remark Prefix", vbTextCompare) > 0 Then
                uiCtrl.Visible = True
                prefixHeaderFound = True
                Exit For
            End If
        End If
    Next uiCtrl

    If Not prefixHeaderFound Then
        MsgBox "The Remark Prefix column heading was not found on UserForm7.", _
               vbExclamation, "Reminder Form"
    End If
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
' which meant every save performed ~20 reads plus ~20 writes ï¿½X and because the OK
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

' Provide the saved names to the modal deletion form.
Public Function GetStaffHistoryForDeletion() As Variant
    GetStaffHistoryForDeletion = LoadStaffHistory()
End Function

' Save a staff name to history, maintaining order (most recent first) and removing duplicates
'Private Sub SaveStaffToHistory(staffName As String)
'    Dim historyArray As Variant
'    Dim newArray() As String
'    Dim i As Integer
'    Dim count As Integer
'    Dim found As Boolean
'
'    On Error Resume Next
'
'    staffName = Trim(staffName)
'    If staffName = "" Then
'        On Error GoTo 0
'        Exit Sub
'    End If
'
'    ' Load current history
'    historyArray = LoadStaffHistory()
'
'    ' Check if name already exists and remove it
'    found = False
'    count = 0
'
'    If UBound(historyArray) >= 0 Then
'        For i = 0 To UBound(historyArray)
'            If historyArray(i) <> staffName Then
'                ReDim Preserve newArray(count)
'                newArray(count) = historyArray(i)
'                count = count + 1
'            Else
'                found = True
'            End If
'        Next i
'    End If
'
'    ' Shift existing entries and add new one at the beginning
'    ' Build final array: [new name] + [up to 19 existing names]
'    Dim finalArray() As String
'    ReDim finalArray(0)
'    finalArray(0) = staffName
'
'    ' Add up to 19 more entries from newArray
'    If count > 0 Then
'        Dim maxToAdd As Integer
'        maxToAdd = IIf(count - 1 < STAFF_HISTORY_MAX_COUNT - 2, count - 1, STAFF_HISTORY_MAX_COUNT - 2)
'        For i = 0 To maxToAdd
'            ReDim Preserve finalArray(i + 1)
'            finalArray(i + 1) = newArray(i)
'        Next i
'    End If
'
'    ' Save to registry ï¿½X ONE write for the whole list.
'    ' There is no trailing-entry cleanup to do: the single value always holds the
'    ' complete list, so shorter lists simply overwrite longer ones.
'    SaveSetting STAFF_HISTORY_SECTION, "StaffHistory", STAFF_HISTORY_LIST_KEY, Join(finalArray, vbTab)
'
'    On Error GoTo 0
'    DebugLog "SaveStaffToHistory: '" & staffName & "' -> position 1 (" & (UBound(finalArray) + 1) & " names stored)"
'End Sub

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

    ' Save to registry ï¿½X ONE write for the whole list.
    ' There is no trailing-entry cleanup to do: the single value always holds the
    ' complete list, so shorter lists simply overwrite longer ones.
    SaveSetting STAFF_HISTORY_SECTION, "StaffHistory", STAFF_HISTORY_LIST_KEY, Join(finalArray, vbTab)

    On Error GoTo 0
    DebugLog "SaveStaffToHistory: '" & staffName & "' -> position 1 (" & (UBound(finalArray) + 1) & " names stored)"
End Sub

' Remove exact-case entries from the saved staff history. Casing variants remain distinct.
Public Function RemoveStaffFromHistory(ByVal staffName As String) As Boolean
    Dim historyArray As Variant
    Dim keep() As String
    Dim i As Long
    Dim count As Long
    Dim historyUpperBound As Long
    Dim found As Boolean
    Dim errorNumber As Long
    Dim errorDescription As String

    On Error GoTo ErrHandler

    historyArray = LoadStaffHistory()
    On Error Resume Next
    Err.Clear
    historyUpperBound = UBound(historyArray)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo ErrHandler

    count = 0
    found = False
    For i = 0 To historyUpperBound
        If StrComp(CStr(historyArray(i)), staffName, vbBinaryCompare) <> 0 Then
            ReDim Preserve keep(count)
            keep(count) = CStr(historyArray(i))
            count = count + 1
        Else
            found = True
        End If
    Next i

    If Not found Then Exit Function

    If count > 0 Then
        SaveSetting STAFF_HISTORY_SECTION, "StaffHistory", STAFF_HISTORY_LIST_KEY, Join(keep, vbTab)
    Else
        SaveSetting STAFF_HISTORY_SECTION, "StaffHistory", STAFF_HISTORY_LIST_KEY, ""
    End If

    RemoveStaffFromHistory = True
    Debug.Print "StaffHistory: removed '" & staffName & "' (" & count & " name(s) remain)"
    Exit Function

ErrHandler:
    errorNumber = Err.Number
    errorDescription = Err.Description
    Debug.Print "StaffHistory: failed to remove '" & staffName & "': " & errorDescription
    Err.Raise errorNumber, "UserForm7.RemoveStaffFromHistory", errorDescription
End Function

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

    ' 1. Session.CurrentUser.Name ï¿½X Exchange/MAPI GAL display name
    If cuName <> "" And InStr(cuName, "@") = 0 Then
        displayName = cuName
        Debug.Print "GetPrimaryAccountSenderName: using CurrentUser.Name"
    End If

    ' 2. Account.UserName ï¿½X sometimes holds the friendly name for IMAP accounts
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

    ' 3. Account.DisplayName ï¿½X last resort (usually the email address here)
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
    
    'Check exact match with type or selection
    For i = 0 To cb.ListCount - 1
        If typed = cb.List(i) Then
            matched = cb.List(i)
            Exit For
        End If
    Next i
    
    'If not exact match, it would do matching typing
    If matched = "" Then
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
' Shift+Delete removes the highlighted dropdown entry, or an exact saved name in
' the editable text, from the history.
Private Sub HandleStaffKeyDown(cb As MSForms.comboBox, ByRef KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ' ---- Shift+Delete: remove the highlighted entry from history ----
    ' Prefer the highlighted row, but also support the editable text matching an
    ' exact saved name when the ComboBox has no ListIndex. Removal is exact-case.
    If KeyCode = vbKeyDelete And (Shift And 1) = 1 Then
        Dim victim As String
        Dim historyArray As Variant
        Dim historyUpperBound As Long
        Dim i As Long

        If cb.ListIndex >= 0 Then
            victim = cb.List(cb.ListIndex)
        Else
            victim = ""
            historyArray = LoadStaffHistory()
            On Error Resume Next
            Err.Clear
            historyUpperBound = UBound(historyArray)
            If Err.Number = 0 Then
                On Error GoTo 0
                For i = 0 To historyUpperBound
                    If StrComp(CStr(historyArray(i)), cb.Text, vbBinaryCompare) = 0 Then
                        victim = CStr(historyArray(i))
                        Exit For
                    End If
                Next i
            Else
                Err.Clear
            End If
            On Error GoTo 0
        End If

        If victim <> "" Then
            On Error GoTo RemoveFailed
            If RemoveStaffFromHistory(victim) Then
                Call RefreshStaffHistoryLists(cb.Name)
            End If
            On Error GoTo 0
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
    Exit Sub

RemoveFailed:
    MsgBox "Could not remove the saved staff name: " & Err.Description, vbExclamation, "Staff History"
    KeyCode = 0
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
            comboBox.ControlTipText = "Shift+Delete removes the selected or exact-matching saved name"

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
'Public Sub SaveAllStaffToHistory()
'    Dim i As Integer
'    Dim staffValue As String
'    Dim staffControl As Control
'
'    On Error Resume Next
'
'    For i = 1 To 10
'        On Error Resume Next
'        Set staffControl = Me.Controls("Staff_" & i)
'        If Not staffControl Is Nothing Then
'            staffValue = Trim(staffControl.Text)
'            If staffValue <> "" Then
'                Call SaveStaffToHistory(staffValue)
'                DebugLog "SaveAllStaffToHistory: Saved '" & staffValue & "' from Staff_" & i
'            End If
'        End If
'        On Error Resume Next
'    Next i
'
'    On Error GoTo 0
'    Debug.Print "SaveAllStaffToHistory: Completed"
'End Sub

' Save all non-empty staff entries to history
Public Sub SaveAllStaffToHistory()
    Dim i As Integer
    Dim staffValue As String
    Dim staffControl As MSForms.Control

    For i = 1 To 10
        Set staffControl = Nothing
        On Error Resume Next
        Set staffControl = Me.Controls("Staff_" & i)
        On Error GoTo 0

        If Not staffControl Is Nothing Then
            ' Appending "" prevents Type Mismatch if .Value is Null
            staffValue = Trim$(CStr(staffControl.Value & ""))
            If staffValue <> "" Then
                Call SaveStaffToHistory(staffValue)
                DebugLog "SaveAllStaffToHistory: Saved '" & staffValue & "' from Staff_" & i
            End If
        Else
            Debug.Print "SaveAllStaffToHistory: Control Staff_" & i & " was not found on " & Me.Name
        End If
    Next i

    Debug.Print "SaveAllStaffToHistory: Completed"
End Sub


'' Set date picker placeholders for Rdate fields
'' Uses RDATE_PLACEHOLDER_TEXT constant (defined at top of module)
'Private Sub SetRdatePlaceholders()
'    Dim i As Integer
'    Dim rdateControl As Control
'
'    On Error Resume Next
'
'    For i = 1 To 10
'        Set rdateControl = Me.Controls("Rdate_" & i)
'        If Not rdateControl Is Nothing Then
'            ' If the field is empty, show placeholder text in grey
'            If rdateControl.Text = "" Then
'                rdateControl.Text = RDATE_PLACEHOLDER_TEXT
'                rdateControl.ForeColor = RGB(169, 169, 169)  ' Gray color for placeholder
'            Else
'                ' If field already has content, show it in black
'                rdateControl.ForeColor = RGB(0, 0, 0)  ' Black color for actual data
'            End If
'
'            Debug.Print "SetRdatePlaceholders: Initialized Rdate_" & i & " with placeholder"
'        End If
'        On Error Resume Next
'    Next i
'
'    On Error GoTo 0
'    Debug.Print "SetRdatePlaceholders: Completed"
'End Sub

' Set date picker placeholders and tooltips for Rdate fields
' Uses RDATE_PLACEHOLDER_TEXT constant (defined at top of module)
Private Sub SetRdatePlaceholders()
    Dim i As Integer
    Dim rdateControl As Control

    On Error Resume Next

    For i = 1 To 10
        Set rdateControl = Me.Controls("Rdate_" & i)
        If Not rdateControl Is Nothing Then
            ' Set hover tooltip for date picker discovery
            rdateControl.ControlTipText = "Please double click to select date"

            ' If the field is empty, show placeholder text in grey
            If rdateControl.Text = "" Then
                rdateControl.Text = RDATE_PLACEHOLDER_TEXT
                rdateControl.ForeColor = RGB(169, 169, 169)  ' Gray color for placeholder
            Else
                ' If field already has content, show it in black
                rdateControl.ForeColor = RGB(0, 0, 0)  ' Black color for actual data
            End If

            Debug.Print "SetRdatePlaceholders: Initialized Rdate_" & i & " with placeholder and tooltip"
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
'Private Sub HandleRdateExit(rdateControl As Control)
'    On Error Resume Next
'
'    ' If field is empty, restore the placeholder
'    If rdateControl.Text = "" Then
'        rdateControl.Text = RDATE_PLACEHOLDER_TEXT
'        rdateControl.ForeColor = RGB(169, 169, 169)  ' Gray color
'        Debug.Print "HandleRdateExit: Restored placeholder in " & rdateControl.Name
'    Else
'        ' Field has content, ensure text is black
'        rdateControl.ForeColor = RGB(0, 0, 0)
'        Debug.Print "HandleRdateExit: Field has content in " & rdateControl.Name & ": " & rdateControl.Text
'    End If
'
'    On Error GoTo 0
'End Sub

' Helper function: Handle when user exits a date field
' Auto-expands valid 2-digit years (e.g. "7/25/27" -> "7/25/2027") on tab-out.
Private Sub HandleRdateExit(rdateControl As Control)
    Dim cleaned As String
    Dim parts() As String
    Dim yrPart As String
    Dim expandedYear As Integer
    Dim parsedDt As Date

    On Error Resume Next

    ' If field is empty, restore the placeholder
    If rdateControl.Text = "" Then
        rdateControl.Text = RDATE_PLACEHOLDER_TEXT
        rdateControl.ForeColor = RGB(169, 169, 169)  ' Gray color
        Debug.Print "HandleRdateExit: Restored placeholder in " & rdateControl.Name
    Else
        cleaned = CleanDateString(rdateControl.Text)
        If cleaned <> "" And IsValidRdate(cleaned) Then
            parts = Split(cleaned, "/")
            If UBound(parts) = 2 Then
                yrPart = Trim$(parts(2))
                If Len(yrPart) = 2 And IsNumeric(yrPart) Then
                    expandedYear = 2000 + CInt(yrPart)
                    parsedDt = DateSerial(expandedYear, CInt(Trim$(parts(0))), CInt(Trim$(parts(1))))
                    rdateControl.Text = Month(parsedDt) & "/" & Day(parsedDt) & "/" & Year(parsedDt)
                End If
            End If
        End If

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
Public Sub OpenCalendarForField(ByVal FieldNumber As Integer)
    Dim dbgStep As String
    On Error GoTo ErrHandler

    dbgStep = "Form_Number_onfocus"
    Me.Form_Number_onfocus = CStr(FieldNumber)

    dbgStep = "reading rdCtl"
    Dim existingDate As String
    existingDate = ""
    Dim anchorLeft As Single, anchorBottom As Single, hasAnchor As Boolean
    On Error Resume Next
    Dim rdCtl As Object
    Set rdCtl = Me.Controls("Rdate_" & FieldNumber)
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

'    dbgStep = "CalPickerForm.InitFor"
'    Me.CalendarIsOpen = True
'    Load CalPickerForm
    dbgStep = "CalPickerForm.InitFor"
    Me.CalendarIsOpen = True
    ' Direct initialization (if not yet loaded, accessing a property in VBA will automatically trigger `Initialize` once; thereafter, the value remains cached).
    CalPickerForm.InitFor Date, existingDate, FieldNumber

    dbgStep = "positioning"
    If hasAnchor Then
        CalPickerForm.StartUpPosition = 0
        CalPickerForm.Left = Me.Left + anchorLeft
        CalPickerForm.Top = Me.Top + anchorBottom + 10
    End If

    dbgStep = "CalPickerForm.Show"
    CalPickerForm.Show vbModeless   ' returns immediately; result via OnDatePicked
    Dim calHWnd As LongPtr, uf7HWnd As LongPtr
    calHWnd = FindWindow("ThunderDFrame", CalPickerForm.Caption)
    uf7HWnd = FindWindow("ThunderDFrame", Me.Caption)
    If calHWnd <> 0 And uf7HWnd <> 0 Then
        SetWindowLongPtr calHWnd, GWLP_HWNDPARENT, uf7HWnd
    End If
    Exit Sub
ErrHandler:
    Me.CalendarIsOpen = False
    MsgBox "Error at [" & dbgStep & "]: " & Err.Description & " (Err " & Err.Number & ")", vbCritical, "Calendar Error"
End Sub


' Called by CalPickerForm when the user picks a date, cancels, or closes the picker
Public Sub OnDatePicked(FieldNumber As Integer, selectedDate As String)
    Me.CalendarIsOpen = False
    If selectedDate <> "" Then
        On Error Resume Next
        Dim rdCtl As MSForms.Control
        Set rdCtl = Me.Controls("Rdate_" & FieldNumber)
        If Not rdCtl Is Nothing Then
            rdCtl.Text = selectedDate
            Call HandleRdateExit(rdCtl)
            rdCtl.SetFocus
        End If
        On Error GoTo 0
    End If
    Me.Repaint
End Sub

' ============================================================================
' ROW-MAJOR TAB-KEY OVERRIDE
' ============================================================================
' The form designer's natural tab order is column-major:
'   Rdate_1 -> Rdate_2 -> ... -> Staff_1 -> Staff_2 -> ... -> Remark_1 -> ...
' But users expect ROW-major navigation across each line:
'   Rdate_N -> Staff_N -> Remark_N -> RemarkPrefix_N -> Rdate_(N+1) -> ...
'
' These KeyDown handlers intercept the Tab key on every row field and redirect
' focus to the next field on the same row (or first field of the next row).
' Shift+Tab is left alone so reverse navigation still uses the designer order.
' For RemarkPrefix_10 (last cell of last row), the override is skipped so
' default Tab can move on to whatever button/control comes after the rows.

' ---- Rdate row (Tab -> Staff on same row) ----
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

' ---- Staff row (Tab -> Remark on same row; Backspace -> dismiss autocomplete) ----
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

' ---- Remark row (Tab -> RemarkPrefix on same row) ----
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

' ---- RemarkPrefix row (Tab -> Rdate of NEXT row; last row falls through) ----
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
    ' Last cell of last row -- let default Tab fire so focus moves to the buttons.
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
            Exit Sub   ' Ctrl/Alt held -- leave alone
    End Select

    If destCtrl = "" Then Exit Sub   ' no override defined, let default fire

    On Error Resume Next
    Me.Controls(destCtrl).SetFocus
    If Err.Number = 0 Then
        KeyCode = 0   ' suppress default tab navigation
        Debug.Print direction & " redirect: " & srcCtrlName & " -> " & destCtrl
    Else
        Debug.Print direction & " redirect FAILED for " & srcCtrlName & " -> " & destCtrl & ": " & Err.Description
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
                NextRowFieldName = ""   ' last cell of last row -- fall through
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
                PrevRowFieldName = ""   ' first cell of first row -- fall through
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

' Returns True if rawText is a valid date in M/D or M/D/YYYY (or M/D/YY) format.
' Empty / blank input returns True (emptiness is checked separately).
'Private Function IsValidRdate(rawText As String) As Boolean
'    Dim cleaned As String
'    Dim parts() As String
'    Dim m As Long, d As Long, y As Long
'    Dim testDt As Date
'
'    cleaned = CleanDateString(rawText)
'    If cleaned = "" Then
'        IsValidRdate = True
'        Exit Function
'    End If
'
'    ' Reject decimals or spaces inside numbers before CLng rounds them
'    If InStr(cleaned, ".") > 0 Then Exit Function
'
'    On Error GoTo BadDate
'    parts = Split(cleaned, "/")
'    If UBound(parts) < 1 Or UBound(parts) > 2 Then GoTo BadDate
'
'    m = CLng(Trim$(parts(0)))
'    d = CLng(Trim$(parts(1)))
'
'    If UBound(parts) = 2 Then
'        ' Require a year if a second slash was typed (rejects "12/25/")
'        If Trim$(parts(2)) = "" Then GoTo BadDate
'
'        y = CLng(Trim$(parts(2)))
'        ' Only convert 2-digit non-negative years (rejects negative years like -50)
'        If y >= 0 And y < 100 Then
'            y = y + 2000
'        End If
'    Else
'        y = FormOpenYear
'    End If
'
'    If m < 1 Or m > 12 Then GoTo BadDate
'    If d < 1 Or d > 31 Then GoTo BadDate
'    If y < 1900 Or y > 2100 Then GoTo BadDate
'
'    ' DateSerial wraps invalid days (e.g. Feb 30 -> Mar 2); catch that
'    testDt = DateSerial(y, m, d)
'    If Month(testDt) <> m Or Day(testDt) <> d Or Year(testDt) <> y Then GoTo BadDate
'
'    IsValidRdate = True
'    Exit Function
'
'BadDate:
'    IsValidRdate = False
'End Function

' Returns True if rawText is a valid date in M/D, M/D/YY, or M/D/YYYY format.
' Empty / blank input returns True (emptiness is checked separately).
Private Function IsValidRdate(rawText As String) As Boolean
    Dim cleaned As String
    Dim parts() As String
    Dim yrPart As String
    Dim m As Long, d As Long, Y As Long
    Dim testDt As Date

    cleaned = CleanDateString(rawText)
    If cleaned = "" Then
        IsValidRdate = True
        Exit Function
    End If

    ' Reject decimals before CLng rounds them
    If InStr(cleaned, ".") > 0 Then Exit Function

    On Error GoTo BadDate
    parts = Split(cleaned, "/")
    If UBound(parts) < 1 Or UBound(parts) > 2 Then GoTo BadDate

    m = CLng(Trim$(parts(0)))
    d = CLng(Trim$(parts(1)))

    If UBound(parts) = 2 Then
        yrPart = Trim$(parts(2))
        ' Allow strictly 2-digit or 4-digit years (rejects "", "2", "202")
        If Not IsNumeric(yrPart) Then GoTo BadDate
        If Len(yrPart) = 2 Then
            Y = 2000 + CLng(yrPart)
        ElseIf Len(yrPart) = 4 Then
            Y = CLng(yrPart)
        Else
            GoTo BadDate
        End If
    Else
        Y = FormOpenYear
    End If

    If m < 1 Or m > 12 Then GoTo BadDate
    If d < 1 Or d > 31 Then GoTo BadDate
    If Y < 1900 Or Y > 2100 Then GoTo BadDate

    ' DateSerial wraps invalid days (e.g. Feb 30 -> Mar 2); catch that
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
    'Dim ojbInspectors As Outlook.Inspectors    'comment on 20261013
    'Set ojbInspectors = Application.Inspectors 'comment on 20261013
    Me.m_foundReply = False
   
    'Update on 20261013
    If client.m_email Is Nothing Then
        MsgBox "Email window (" & client.m_CurrentOwnerCaption & ") was closed. Please mark Rdate again.", vbExclamation
        client.ReleaseGlobalLock
        Unload Me
        Exit Sub
    End If
    
    'End of update on 20261013
    
    Call PerfBegin("OK click")

    If Not ValidateAllRdates() Then Exit Sub
    Call PerfMark("validation (incl. holiday check)")

    ' IMPORTANT: Do NOT access Outlook objects in the initial check
    ' Accessing Outlook objects can cause deadlock when Outlook is in modal state
    ' (e.g., attachment dialog, compose window, etc.)
    ' Instead, just proceed with form processing and handle errors gracefully

    On Error GoTo ErrHandler

    ReDim R_rec_A(4, 10) As String

    'Test_mode = "N"

    Call ReadFirstLineOfEmail
    
    Dim II As Integer
    For II = 1 To 10
        Call Save_all_Click(II)
    Next

    ' Sort R_rec_A by date (column 1) using locale-independent parsing
    Call SortRRecArrayByDate(R_rec_A)

    Dim i As Integer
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
            Dim R_DATE_VAL As Variant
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
    ' Save all staff entries to history BEFORE AddAllEntriesToCurrentEmail / Unload Me
    Call SaveAllStaffToHistory
    Call PerfMark("SaveAllStaffToHistory")

    If entryCount > 0 Then
        Debug.Print "=== Sorting " & entryCount & " entries by date ==="
        Call SortEntriesByDate(allEntries, entryCount)

        Debug.Print "=== Making single call to AddAllEntriesToCurrentEmail with " & entryCount & " sorted entries ==="
        Call PerfMark("collect + sort entries")
        Call ClearTIXILinesFromEmail
        Call PerfMark("ClearTIXILinesFromEmail")
        Call AddAllEntriesToCurrentEmail(allEntries)
        Call PerfMark("AddAllEntriesToCurrentEmail")
    Else
        Debug.Print "No valid entries found - skipping email update"
    End If

    ' Clean up references before single Unload Me
    Set client.m_email = Nothing
    Set Me.m_TargetMail = Nothing
    Set TriggeringInspector = Nothing
    TriggeringWindowHandle = 0

    Unload Me
    Exit Sub

ErrHandler:
    Debug.Print "Error in CommandButton1_Click: " & Err.Description
    MsgBox "Please open an email for editing, including an inline Reading Pane Reply/Reply All, before using this plugin." & vbCrLf & vbCrLf & "You can either:" & vbCrLf & "1. Open an email in its own editor window, or" & vbCrLf & "2. Start Reply or Reply All in the Reading Pane", vbExclamation, "No Email Available"
    
    'set object to nothing before unload on 20261029
    Set client.m_email = Nothing
    Set Me.m_TargetMail = Nothing
    Set TriggeringInspector = Nothing
    TriggeringWindowHandle = 0
    'Set wordDoc = Nothing
    'End of set object to nothing before unload on 20261029
    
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
    ' parses to today's date ï¿½X so empties sorted ahead of real future dates and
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
'Private Function ParseDateExplicit(dateStr As String) As Date
'    Dim parts() As String
'    Dim m As Long, d As Long, Y As Long
'
'    On Error GoTo BadDate
'
'    dateStr = CleanDateString(dateStr)
'    If dateStr = "" Then GoTo BadDate
'
'    parts = Split(dateStr, "/")
'
'    m = CLng(parts(0))
'    d = CLng(parts(1))
'
'    If UBound(parts) >= 2 And Trim(parts(2)) <> "" Then
'        Y = CLng(parts(2))
'        If Y < 100 Then Y = Y + 2000
'    Else
'        Y = FormOpenYear
'    End If
'
'    ParseDateExplicit = DateSerial(Y, m, d)
'    Exit Function
'
'BadDate:
'    ParseDateExplicit = Date   ' Use today's date when parsing fails.
'End Function

' Parse date string explicitly as M/D, M/D/YY, or M/D/YYYY format (locale-independent)
Private Function ParseDateExplicit(dateStr As String) As Date
    Dim parts() As String
    Dim yrPart As String
    Dim m As Long, d As Long, Y As Long

    On Error GoTo BadDate

    dateStr = CleanDateString(dateStr)
    If dateStr = "" Then GoTo BadDate

    parts = Split(dateStr, "/")
    m = CLng(Trim$(parts(0)))
    d = CLng(Trim$(parts(1)))

    If UBound(parts) >= 2 And Trim$(parts(2)) <> "" Then
        yrPart = Trim$(parts(2))
        If Len(yrPart) = 2 Then
            Y = 2000 + CLng(yrPart)
        Else
            Y = CLng(yrPart)
        End If
    Else
        Y = FormOpenYear
    End If

    ParseDateExplicit = DateSerial(Y, m, d)
    Exit Function

BadDate:
    ParseDateExplicit = Date
End Function

' Compatible with Office 2010-2024 (preserves trailing blank array entries).
Sub AddAllEntriesToCurrentEmail(allEntries() As String)
    Debug.Print "=== AddAllEntriesToCurrentEmail STARTED ==="
    
    Dim olItem As Object
    Dim olInspector As Object ' Use Object for early/late binding compatibility across versions.
    Dim wdDoc As Object       ' Word.Document
    Dim currentParagraph As Object ' Word.Paragraph
    Dim tixiRange As Object   ' Word.Range
    Dim dateRange As Object   ' Word.Range
    
    Dim i As Integer
    Dim entryParts() As String
    Dim dateVal As String, staffVal As String, remarkVal As String
    Dim tixiText As String
    Dim paraText As String
    Dim textInserted As Boolean
    
    ' Added: count intentional blank entries at the start of the array (output last when inserting in reverse).
    Dim expectedBlankLines As Integer
    expectedBlankLines = 0
    
    On Error GoTo ErrHandler
    textInserted = False
    
    If client.m_email Is Nothing Then
        Debug.Print "ERROR: Reply email window not found!."
        GoTo CleanUpAndExit
    End If
    
    Set olItem = client.m_email

    If client.m_UsingInlineReply Then
        Set wdDoc = client.m_InlineWordEditor
    Else
        Set olInspector = client.m_email.GetInspector
        If olInspector Is Nothing Or olItem Is Nothing Then
            Err.Raise vbObjectError + 513, "AddAllEntriesToCurrentEmail", "Inspector or MailItem is unavailable."
        End If

        client.m_email.Display
        If olInspector.IsWordMail And olInspector.EditorType = 4 Then
            Set wdDoc = olInspector.WordEditor
        End If
    End If

    If wdDoc Is Nothing Then
        Err.Raise vbObjectError + 514, "AddAllEntriesToCurrentEmail", "The active reply does not expose a Word editor."
    End If

    Debug.Print "Email uses Word editor, inserting text at top"
        
        ' 1. Count blank entries at the start of the array (reverse insertion outputs these last).
        For i = LBound(allEntries) To UBound(allEntries)
            If Trim(Replace(allEntries(i), "|", "")) = "" Then
                expectedBlankLines = expectedBlankLines + 1
            Else
                Exit For ' Stop at the first nonblank entry.
            End If
        Next i
        Debug.Print "Expected blank lines to keep at the very top: " & expectedBlankLines
        
        ' 2. Insert in reverse to preserve the array order.
        For i = UBound(allEntries) To LBound(allEntries) Step -1
            entryParts = Split(allEntries(i), "|")
            dateVal = "": staffVal = "": remarkVal = ""
            
            If UBound(entryParts) >= 0 Then dateVal = Trim(entryParts(0))
            If UBound(entryParts) >= 1 Then staffVal = Trim(entryParts(1))
            If UBound(entryParts) >= 2 Then remarkVal = Trim(entryParts(2))
            
            '  Insert a line break directly for a completely blank entry.
            If dateVal = "" And staffVal = "" And remarkVal = "" Then
                Set tixiRange = wdDoc.Range(0, 0)
                tixiRange.InsertBefore vbCrLf
            Else
                ' Build the reminder text.
                If staffVal = "" And remarkVal = "" Then
                    tixiText = "TIXI " & dateVal
                Else
                    tixiText = "TIXI " & dateVal & " | " & staffVal
                    If remarkVal <> "" Then tixiText = tixiText & " | " & remarkVal
                End If
                
                If Trim(tixiText) <> "" Then
                    Set tixiRange = wdDoc.Range(0, 0)
                    tixiRange.InsertBefore Trim(tixiText) & vbCrLf
                    
                    Set tixiRange = wdDoc.Paragraphs(1).Range
                    tixiRange.End = tixiRange.End - 1
                    
                    With tixiRange.Font
                        .Bold = True
                        .Size = 16
                    End With
                    
                    If dateVal <> "" Then
                        Set dateRange = wdDoc.Range(tixiRange.Start, tixiRange.End)
                        Dim dateStartPos As Integer
                        dateStartPos = InStr(tixiRange.Text, dateVal)
                        
                        If dateStartPos > 0 Then
                            dateRange.Start = tixiRange.Start + dateStartPos - 1
                            dateRange.End = dateRange.Start + Len(dateVal)
                            
                            With dateRange.Font
                                .Color = RGB(255, 0, 0) 'font red in color
                            End With
                            dateRange.HighlightColorIndex = 7 ' 7 = wdYellow
                        End If
                    End If
                End If
            End If
        Next i
        
        ' ======================================================
        ' === Fix: remove only extra leading blank lines while preserving user-requested blank entries. ===
        ' ======================================================
        On Error Resume Next
        Dim blankLineCount As Integer
        blankLineCount = 0
        
        Do While wdDoc.Paragraphs.count > 0
            Set currentParagraph = wdDoc.Paragraphs(1)
            paraText = currentParagraph.Range.Text
            
            paraText = Replace(paraText, vbCr, "")
            paraText = Replace(paraText, vbLf, "")
            paraText = Replace(paraText, Chr(160), "")
            paraText = Trim(paraText)
            
            If Len(paraText) = 0 And wdDoc.Paragraphs.count > 1 Then
                blankLineCount = blankLineCount + 1
                ' Delete a blank line only when the count exceeds the number requested in the input array.
                If blankLineCount > expectedBlankLines Then
                    currentParagraph.Range.Delete
                Else
                    ' This is a requested blank entry. Preserve it and stop cleaning at the top.
                    ' Stop cleanup when the top entry is intentionally blank.
                    Exit Do
                End If
            Else
                Exit Do
            End If
        Loop
        On Error GoTo ErrHandler
        ' ======================================================
        
        olItem.Save
        textInserted = True
    
    If Not olItem Is Nothing Then
        Call HandleCCReminderAddress(olItem)
    End If
    
    Debug.Print "=== AddAllEntriesToCurrentEmail COMPLETED successfully ==="
    GoTo CleanUpAndExit

ErrHandler:
    Debug.Print "Error in AddAllEntriesToCurrentEmail: " & Err.Description
    If Err.Number <> 0 Then
        MsgBox "Error: " & Err.Description, vbCritical, "Email Editing Error"
    End If

CleanUpAndExit:
    On Error Resume Next
    Set client.m_email = Nothing
    'Set Me.m_TargetMail = Nothing
    'Set TriggeringInspector = Nothing
    'TriggeringWindowHandle = 0
    Set wdDoc = Nothing
    Set tixiRange = Nothing
    Set dateRange = Nothing
    'Unload Me
End Sub

' Handle CC reminder address - remove old addresses and add new reminderbot address
Private Sub HandleCCReminderAddress(olItem As Object)
    Dim newCCAddress As String
    'Dim newCCAddress2 As String
    'Dim oldReminderAddresses() As String
    Dim i As Integer
    Dim recipient As Outlook.recipient
    Dim newRecipient As Outlook.recipient
    Dim ccExists As Boolean
    Dim ccExistsA, ccExistB As Boolean
    Dim addressToCheck As String
    Dim j As Integer

    On Error GoTo ErrHandler

    Debug.Print "=== HandleCCReminderAddress STARTED ==="

    ' Define the new reminder address
    newCCAddress = "reminderbot@longshore.com.hk"
    
    ' Step 2: Check if reminderbot already exists in CC
    Debug.Print "Checking if " & newCCAddress & " exists in CC..."
    ccExistsA = False
    'ccExistsB = False
    ccExists = False

    For i = olItem.Recipients.count To 1 Step -1
        Set recipient = olItem.Recipients.item(i)
        If InStr(1, recipient.Address, newCCAddress, vbTextCompare) > 0 Then
            If recipient.Type = olCC Then
                ccExistsA = True
            Else
                olItem.Recipients.Remove i
            End If
            'Debug.Print newCCAddress & " already exists in CC field - skipping"
            'Exit For
        End If

        'If ccExistsA = True And ccExistsB = True Then
        If ccExistsA = True Then
            ccExists = True
            Debug.Print newCCAddress & " already exists in CC field - skipping"
            Exit For
        End If
    Next i

    ' Step 3: Add reminderbot to CC if not found
    If Not ccExists Then
        Debug.Print newCCAddress & " NOT found all in CC - adding it"

        ' Add reminderbot using Recipients.Add with Type = olCC
        'Set newRecipient = olItem.recipients.Add(newCCAddress)
        'newRecipient.Type = olCC
        If ccExistsA = False And ccExistsB = False Then
            Set newRecipient = olItem.Recipients.Add(newCCAddress)
            newRecipient.Type = olCC
            'Set newRecipient = olItem.Recipients.Add(newCCAddress2)
            'newRecipient.Type = olCC
            'olItem.Recipients.ResolveAll
        ElseIf ccExistsA = False Then
            Set newRecipient = olItem.Recipients.Add(newCCAddress)
            newRecipient.Type = olCC
        'ElseIf ccExistsB = False Then
            'Set newRecipient = olItem.Recipients.Add(newCCAddress2)
            'newRecipient.Type = olCC
        End If
        

        ' Resolve the recipient to ensure it's properly formatted
        'If newRecipient.Resolve Then
        If olItem.Recipients.ResolveAll Then
            'Debug.Print "Added and resolved " & newCCAddress & ", " & newCCAddress2 & " to CC field"
            Debug.Print "Added and resolved " & newCCAddress & " to CC field"
        Else
            'Debug.Print "Added " & newCCAddress & ", " & newCCAddress2 & " to CC field (not resolved)"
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
        R_rec_A(1, L_Count) = ""                                   ' No fill date -> no save
    Else
        R_rec_A(1, L_Count) = "R" & cleanedDate                    ' add R prefix to date
    End If

    staffValue = Nz(tbStaff.Value, "")
    R_rec_A(2, L_Count) = staffValue                              ' staff name

    ' NOTE: staff history is NOT saved here.  SaveAllStaffToHistory runs once at
    ' the end of CommandButton1_Click and covers every row ï¿½X including rows with
    ' no valid date, which this path never reaches.  Saving here as well meant
    ' every name was written to the registry twice.

    R_rec_A(3, L_Count) = Nz(tbRemark.Value, "")                   ' remark
    R_rec_A(4, L_Count) = L_Count

End Sub


Sub ReadFirstLineOfEmail()
    Debug.Print "=== ReadFirstLineOfEmail STARTED ==="
    ' This function is optional - it just reads the first line for debugging
    ' If it fails, we continue anyway since it's not critical

    Dim emailBody As String
    Dim firstLine As String
    Dim olInspector As Outlook.inspector

    On Error Resume Next

    'Update on 20261013
    If client.m_email Is Nothing Then
        Debug.Print "ReadFirstLineOfEmail: No email selected - continuing anyway"
        Exit Sub
    End If
    
    Set olInspector = client.m_email.GetInspector
    
    'Set olItem = client.m_email
    
    emailBody = client.m_email.body
    If Len(emailBody) > 0 Then
        firstLine = Split(emailBody, vbCrLf)(0)
        Debug.Print "First line: " & firstLine
    Else
        Debug.Print "Email body is empty"
    End If
    'end of update on 20261013
    
    On Error GoTo 0
    Debug.Print "=== ReadFirstLineOfEmail COMPLETED ==="
End Sub

' ============================================================================
' RDATE CALENDAR ICON BUTTONS (Rdate_1 .. Rdate_10) - Double Width & Font
' ============================================================================
' Checks whether a specific font is installed in the current VBA host environment.
Private Function IsFontInstalled(ByVal fontName As String) As Boolean
    Dim testFont As StdFont
    On Error Resume Next
    Set testFont = New StdFont
    testFont.Name = fontName
    IsFontInstalled = (StrComp(testFont.Name, fontName, vbTextCompare) = 0)
    Set testFont = Nothing
    On Error GoTo 0
End Function

' Initializes clickable calendar icon buttons at the right edge of Rdate_1 to Rdate_10.
' Uses U+1F4C5 in Segoe UI Symbol on Windows 8/10/11, and falls back to U+25A6 (grid)
' on Windows 7 with Office 2010 where U+1F4C5 is unavailable.
'Private Sub InitRdateCalendarIcons()
'    Dim i As Integer
'    Dim tb As MSForms.TextBox
'    Dim lbl As MSForms.label
'    Dim handler As clsRdateCalBtn
'    Dim existingCtrl As Object
'    Dim supportsCalendarGlyph As Boolean
'    Const ICON_WIDTH As Single = 24
'
'    ' Segoe UI Emoji presence reliably indicates Windows 8/10/11 (where Segoe UI Symbol includes U+1F4C5)
'    supportsCalendarGlyph = IsFontInstalled("Segoe UI Emoji")
'    Set mCalBtnHandlers = New Collection
'
'    For i = 1 To 10
'        Set tb = Me.Controls("Rdate_" & i)
'
'        ' Switch IME to half-width alphanumeric mode automatically for date entry
'        tb.IMEMode = fmIMEModeOff
'
'        ' Guard against duplicate control creation
'        Set existingCtrl = Nothing
'        On Error Resume Next
'        Set existingCtrl = Me.Controls("CalBtn_" & i)
'        On Error GoTo 0
'
'        If existingCtrl Is Nothing Then
'            ' Shrink Rdate_i width so the calendar button sits flush on the right edge
'            tb.Width = tb.Width - ICON_WIDTH
'
'            ' Create the clickable calendar icon label
'            Set lbl = Me.Controls.Add("Forms.Label.1", "CalBtn_" & i, True)
'            With lbl
'                .Left = tb.Left + tb.Width
'                .Top = tb.Top
'                .Width = ICON_WIDTH
'                .Height = tb.Height
'                .TextAlign = fmTextAlignCenter
'                .BorderStyle = fmBorderStyleSingle
'                .BorderColor = &H808080
'                .BackStyle = fmBackStyleOpaque
'                .BackColor = &HF5F5F5
'                .ForeColor = &H222222
'                .ControlTipText = "Select Date"
'                .Font.Name = "Segoe UI Symbol"
'
'                If supportsCalendarGlyph Then
'                    ' Windows 8 / 10 / 11 (Office 2013-2024): Large calendar emoji
'                    .Font.Name = "Segoe UI Emoji"
'                    .Font.Size = 14
'                    .Caption = ChrW(&HD83D) & ChrW(&HDCC5) ' U+1F4C5 Calendar
'                Else
'                    ' Windows 7 with Office 2010: Built-in orthogonal crosshatch grid glyph
'                    .Font.Name = "Segoe UI Symbol"
'                    .Font.Size = 14
'                    .Caption = ChrW(&H25A6) ' U+25A6 Square with Orthogonal Crosshatch Fill
'                End If
'
'            End With
'        Else
'            Set lbl = existingCtrl
'        End If
'
'        Set handler = New clsRdateCalBtn
'        Set handler.BtnLabel = lbl
'        handler.FieldNumber = i
'        Set handler.ParentForm = Me
'        mCalBtnHandlers.Add handler
'    Next i
'End Sub

' Initializes clickable colorful calendar icon buttons at the right edge of Rdate_1 to Rdate_10.
Private Sub InitRdateCalendarIcons()
    Dim i As Integer
    Dim tb As MSForms.TextBox
    Dim lbl As MSForms.label
    Dim handler As clsRdateCalBtn
    Dim existingCtrl As Object
    Dim calPic As StdPicture
    Const ICON_WIDTH As Single = 24
    Const BTN_BG As Long = &HF5F5F5

    Set calPic = CreateCalendarIconPicture(BTN_BG, 24)
    Set mCalBtnHandlers = New Collection

    For i = 1 To 10
        Set tb = Me.Controls("Rdate_" & i)

        ' Switch IME to half-width alphanumeric mode automatically for date entry
        tb.IMEMode = fmIMEModeOff

        ' Guard against duplicate control creation
        Set existingCtrl = Nothing
        On Error Resume Next
        Set existingCtrl = Me.Controls("CalBtn_" & i)
        On Error GoTo 0

        If existingCtrl Is Nothing Then
            tb.Width = tb.Width - ICON_WIDTH
            Set lbl = Me.Controls.Add("Forms.Label.1", "CalBtn_" & i, True)
            With lbl
                .Left = tb.Left + tb.Width
                .Top = tb.Top
                .Width = ICON_WIDTH
                .Height = tb.Height
                .BorderStyle = fmBorderStyleSingle
                .BorderColor = &H808080
                .BackStyle = fmBackStyleOpaque
                .BackColor = BTN_BG
                .Caption = ""
                .PicturePosition = fmPicturePositionCenter
                Set .Picture = calPic
                .ControlTipText = "Select Date"
            End With
        Else
            Set lbl = existingCtrl
        End If

        Set handler = New clsRdateCalBtn
        Set handler.BtnLabel = lbl
        handler.FieldNumber = i
        Set handler.ParentForm = Me
        mCalBtnHandlers.Add handler
    Next i
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim i As Integer
    On Error Resume Next
    For i = 1 To 10
        Me.Controls("CalBtn_" & i).BackColor = &HF5F5F5
    Next i
End Sub


' Draws a crisp, proportionally scaled colorful calendar icon in memory as an StdPicture.
' Works identically across Windows 7-11 and Office 2010-2024 with zero external files.
Private Function CreateCalendarIconPicture(Optional ByVal bgColor As Long = &HF5F5F5, Optional ByVal iconSize As Long = 20) As StdPicture
    Dim W As Long, H As Long
    Dim bmi As BITMAPINFOHEADER
    Dim pBits As LongPtr
    Dim hBmp As LongPtr
    Dim px() As Long
    Dim r As Long, c As Long, idx As Long
    Dim colBg As Long, colBorder As Long, colHeader As Long
    Dim colWhite As Long, colGrid As Long, colRing As Long, colToday As Long
    Dim pad As Long, ringLeft As Long, ringRight As Long
    Dim topEdge As Long, botEdge As Long, leftEdge As Long, rightEdge As Long
    Dim hdrBottom As Long
    Dim pd As PICTDESC_BMP
    Dim iidIPicture As GUID
    Dim pic As IPicture

    If iconSize < 16 Then iconSize = 16
    W = iconSize
    H = iconSize
    ReDim px(0 To (W * H) - 1)

    ' Convert VB RGB color to GDI 0x00RRGGBB format
    colBg = ((bgColor And &HFF&) * &H10000) Or (bgColor And &HFF00&) Or ((bgColor And &HFF0000) \ &H10000)
    colBorder = &H334155   ' Dark slate border
    colHeader = &HDC2626   ' Vibrant red calendar header
    colWhite = &HFFFFFF    ' Crisp white body
    colGrid = &H94A3B8     ' Medium gray date squares
    colRing = &H1E293B     ' Dark binder rings
    colToday = &H2563EB    ' Blue highlight square for active date

    ' Proportional layout metrics
    pad = 1
    topEdge = pad + 1
    botEdge = H - 1 - pad
    leftEdge = pad
    rightEdge = W - 1 - pad
    hdrBottom = topEdge + CLng((botEdge - topEdge) * 0.28)
    ringLeft = leftEdge + CLng((rightEdge - leftEdge) * 0.26)
    ringRight = rightEdge - CLng((rightEdge - leftEdge) * 0.26)

    For r = 0 To H - 1
        For c = 0 To W - 1
            idx = r * W + c
            px(idx) = colBg

            ' Top binding rings (2px wide for crisp visibility at larger sizes)
            If (r >= 0 And r <= topEdge + 1) And _
               ((c >= ringLeft And c <= ringLeft + 1) Or (c >= ringRight - 1 And c <= ringRight)) Then
                px(idx) = colRing

            ' Main calendar body frame
            ElseIf r >= topEdge And r <= botEdge And c >= leftEdge And c <= rightEdge Then
                If r = topEdge Or r = botEdge Or c = leftEdge Or c = rightEdge Then
                    px(idx) = colBorder
                ElseIf r < hdrBottom Then
                    px(idx) = colHeader
                ElseIf r = hdrBottom Then
                    px(idx) = colBorder
                Else
                    px(idx) = colWhite
                End If
            End If
        Next c
    Next r

    ' Draw a clean 4x3 grid of 2x2 date blocks inside the white body
    Dim bodyTop As Long, bodyH As Long, bodyLeft As Long, bodyW As Long
    Dim gr As Long, gc As Long, py As Long, pxPos As Long, dotColor As Long
    bodyTop = hdrBottom + 2
    bodyH = botEdge - bodyTop - 1
    bodyLeft = leftEdge + 2
    bodyW = rightEdge - bodyLeft - 1

    If bodyH >= 6 And bodyW >= 8 Then
        For gr = 0 To 2
            py = bodyTop + CLng((gr + 0.5) * bodyH / 3) - 1
            For gc = 0 To 3
                pxPos = bodyLeft + CLng((gc + 0.5) * bodyW / 4) - 1
                If gr = 1 And gc = 2 Then
                    dotColor = colToday
                Else
                    dotColor = colGrid
                End If
                px(py * W + pxPos) = dotColor
                px(py * W + pxPos + 1) = dotColor
                px((py + 1) * W + pxPos) = dotColor
                px((py + 1) * W + pxPos + 1) = dotColor
            Next gc
        Next gr
    End If

    With bmi
        .biSize = LenB(bmi)
        .biWidth = W
        .biHeight = -H         ' Negative height = top-down DIB
        .biPlanes = 1
        .biBitCount = 32
        .biCompression = 0     ' BI_RGB
    End With

    hBmp = CreateDIBSection(0, bmi, 0, pBits, 0, 0)
    If hBmp = 0 Or pBits = 0 Then Exit Function

    RtlMoveMemory pBits, px(0), W * H * 4

    With pd
        .Size = LenB(pd)
        .Type = 1              ' PICTYPE_BITMAP
        .hBmp = hBmp
        .hPal = 0
    End With

    With iidIPicture
        .Data1 = &H7BF80980
        .Data2 = &HBF32
        .Data3 = &H101A
        .Data4(0) = &H8B: .Data4(1) = &HBB: .Data4(2) = &H0: .Data4(3) = &HAA
        .Data4(4) = &H0: .Data4(5) = &H30: .Data4(6) = &HC: .Data4(7) = &HAB
    End With

    If OleCreatePictureIndirect(pd, iidIPicture, 1, pic) = 0 Then
        Set CreateCalendarIconPicture = pic
    End If
End Function

