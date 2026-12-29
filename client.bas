Attribute VB_Name = "client"
Option Explicit
' ============================================================================
' PUBLIC HOLIDAY CACHE  (common to client and server)
' Populated once at Application_Startup via LoadPublicHolidays.
' Accessible from CalendarForm1, UserForm7, and server modules.
' Updated on 20261204
' Updated by Rayon Chan
' ============================================================================

' ============================================================================
' PUBLIC HOLIDAY CACHE & WINDOW MANAGEMENT API DECLARATIONS (64-bit Optimized)
' ============================================================================
'Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
'Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
#If Win64 Then
    Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#Else
    Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#End If

Private Const GWLP_HWNDPARENT As Long = -8
Private Const MF_STRING As Long = &H0
Private Const MF_GRAYED As Long = &H1
Private Const TPM_RIGHTBUTTON As Long = &H2
Private Const TPM_RETURNCMD As Long = &H100
Private Const REMARK_MENU_COPY As Long = 1
Private Const REMARK_MENU_PASTE As Long = 2

Private Type REMARK_MENU_POINT
    X As Long
    Y As Long
End Type

Private Declare PtrSafe Function CreatePopupMenu Lib "user32" () As LongPtr
Private Declare PtrSafe Function AppendMenuW Lib "user32" ( _
    ByVal hMenu As LongPtr, ByVal uFlags As Long, _
    ByVal uIDNewItem As LongPtr, ByVal lpNewItem As LongPtr) As Long
Private Declare PtrSafe Function TrackPopupMenu Lib "user32" ( _
    ByVal hMenu As LongPtr, ByVal uFlags As Long, _
    ByVal X As Long, ByVal Y As Long, ByVal nReserved As Long, _
    ByVal hWnd As LongPtr, ByVal prcRect As LongPtr) As Long
Private Declare PtrSafe Function DestroyMenu Lib "user32" ( _
    ByVal hMenu As LongPtr) As Long
Private Declare PtrSafe Function GetCursorPos Lib "user32" ( _
    ByRef lpPoint As REMARK_MENU_POINT) As Long
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr

' Start to add global lock for reminder on 20261005
Private m_IsFormOpen As Boolean      ' Gobal lock flag
Public m_CurrentOwnerCaption As String ' indicate which current email use this form
Public m_email As Outlook.MailItem   'indicator the email
Public m_UsingInlineReply As Boolean
Public m_InlineWordEditor As Object
Private mLastHolidayFetchFail As Date

'2026
'20261026   --  v0.0.3
'20261109   --  v0.0.4
'20261120   --  v0.0.5
'20261124   --  v0.0.6
'20261204   --  v0.0.7
'202?????   --  v0.0.8
Public Const m_version As String = "v0.0.8"
' end to global lock for reminder on 20261005

Public gPublicHolidays As Collection

'Start to add to global instead of form on 20261030
Public m_ActiveForm As Object
Public m_foundReply As Boolean
Public m_TargetMail As Object
'End to add to global instead of form on 20261030

' Display the native Copy/Paste popup for a Remark text box.
Public Sub ShowRemarkContextMenu(ByVal targetTextBox As MSForms.TextBox)
    Dim hMenu As LongPtr
    Dim menuPoint As REMARK_MENU_POINT
    Dim copyCaption As String
    Dim pasteCaption As String
    Dim selectedCommand As Long
    Dim errorDescription As String

    On Error GoTo ShowFailed
    If targetTextBox Is Nothing Then
        Err.Raise vbObjectError + 607, "client.ShowRemarkContextMenu", _
                  "A Remark text box is required."
    End If

    hMenu = CreatePopupMenu()
    If hMenu = 0 Then
        Err.Raise vbObjectError + 608, "client.ShowRemarkContextMenu", _
                  "Windows could not create the popup menu."
    End If

    copyCaption = "Copy"
    If targetTextBox.SelLength = 0 Then
        selectedCommand = MF_STRING Or MF_GRAYED
    Else
        selectedCommand = MF_STRING
    End If
    If AppendMenuW(hMenu, selectedCommand, REMARK_MENU_COPY, StrPtr(copyCaption)) = 0 Then
        Err.Raise vbObjectError + 609, "client.ShowRemarkContextMenu", _
                  "Windows could not add the Copy menu item."
    End If

    pasteCaption = "Paste"
    If targetTextBox.Enabled And Not targetTextBox.Locked Then
        selectedCommand = MF_STRING
    Else
        selectedCommand = MF_STRING Or MF_GRAYED
    End If
    If AppendMenuW(hMenu, selectedCommand, REMARK_MENU_PASTE, StrPtr(pasteCaption)) = 0 Then
        Err.Raise vbObjectError + 610, "client.ShowRemarkContextMenu", _
                  "Windows could not add the Paste menu item."
    End If

    If GetCursorPos(menuPoint) = 0 Then
        Err.Raise vbObjectError + 611, "client.ShowRemarkContextMenu", _
                  "Windows could not locate the pointer."
    End If

    selectedCommand = TrackPopupMenu( _
        hMenu, TPM_RIGHTBUTTON Or TPM_RETURNCMD, _
        menuPoint.X, menuPoint.Y, 0, GetForegroundWindow(), 0)
    DestroyMenu hMenu
    hMenu = 0

    Select Case selectedCommand
        Case REMARK_MENU_COPY
            If targetTextBox.SelLength > 0 Then targetTextBox.Copy
        Case REMARK_MENU_PASTE
            If targetTextBox.Enabled And Not targetTextBox.Locked Then targetTextBox.Paste
    End Select
    Exit Sub

ShowFailed:
    errorDescription = Err.Description
    If hMenu <> 0 Then
        On Error Resume Next
        DestroyMenu hMenu
        On Error GoTo 0
    End If
    MsgBox "Could not show the Remark copy/paste menu: " & errorDescription, _
           vbExclamation, "Remark"
End Sub

' Fetches Hong Kong public holidays from 1823.gov.hk with tight HTTP timeouts
' and a 10-minute failure cooldown so offline/proxy environments never freeze the UI.
Public Sub LoadPublicHolidays()
    Dim tempHolidays As Collection
    Dim http As Object
    Dim respText As String
    Dim regex As Object
    Dim matches As Object
    Dim m As Object
    Dim dateStr As String

    ' Return immediately if valid holiday data is already cached
    If Not gPublicHolidays Is Nothing Then
        If gPublicHolidays.count > 0 Then Exit Sub
    End If

    ' Enforce a 10-minute cooldown after a failed fetch to prevent repeated UI freezes
    If mLastHolidayFetchFail <> 0 Then
        If DateDiff("n", mLastHolidayFetchFail, Now) < 10 Then Exit Sub
    End If

    On Error GoTo ErrHandler
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    If http Is Nothing Then GoTo ErrHandler

    ' Set tight timeouts in milliseconds (Resolve: 1s, Connect: 1.5s, Send: 1.5s, Receive: 1.5s)
    http.SetTimeouts 1000, 1500, 1500, 1500
    http.Open "GET", "https://www.1823.gov.hk/common/ical/en.json", False
    http.Send

    If http.Status <> 200 Then GoTo ErrHandler
    respText = http.responseText

    Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = """dtstart""\s*:\s*\[\s*""(\d{8})"""
    regex.Global = True

    If Not regex.Test(respText) Then GoTo ErrHandler

    Set tempHolidays = New Collection
    Set matches = regex.Execute(respText)
    For Each m In matches
        dateStr = m.SubMatches(0)
        On Error Resume Next
        tempHolidays.Add dateStr, dateStr
        On Error GoTo ErrHandler
    Next m

    If tempHolidays.count > 0 Then
        Set gPublicHolidays = tempHolidays
        mLastHolidayFetchFail = 0
    Else
        GoTo ErrHandler
    End If
    Exit Sub

ErrHandler:
    Debug.Print "LoadPublicHolidays failed: " & Err.Description
    mLastHolidayFetchFail = Now
    Set gPublicHolidays = Nothing
End Sub

' Return True if d falls on a HK public holiday.
Public Function IsPublicHoliday(ByVal d As Date) As Boolean
    If gPublicHolidays Is Nothing Then
        Debug.Print "IsPublicHoliday: gPublicHolidays is Nothing - triggering lazy load"
        Call LoadPublicHolidays
    End If
    
    If gPublicHolidays Is Nothing Then
        Debug.Print "IsPublicHoliday: gPublicHolidays still Nothing after load - returning False"
        IsPublicHoliday = False
        Exit Function
    End If
    
    Dim dStr As String
    dStr = Format(d, "yyyymmdd")
    Debug.Print "IsPublicHoliday: Checking " & dStr & " against " & gPublicHolidays.count & " holidays"
    
    On Error Resume Next
    Dim item As Variant
    item = gPublicHolidays(dStr)
    If Err.Number = 0 Then
        IsPublicHoliday = True
    Else
        IsPublicHoliday = False
    End If
    On Error GoTo 0
    Debug.Print "IsPublicHoliday: Match result for " & dStr & " = " & IsPublicHoliday
End Function
' End of Updated on 20261030

' Release the window lock when the form closes
Public Sub ReleaseGlobalLock()
    m_IsFormOpen = False
    Set client.m_email = Nothing
    Set client.m_TargetMail = Nothing
    Set client.m_InlineWordEditor = Nothing
    m_UsingInlineReply = False
    m_CurrentOwnerCaption = ""
    Set m_ActiveForm = Nothing
End Sub

' Safely unloads UserForm7 if it is still open in VBA.UserForms
Public Sub ForceCloseReminderForm()
    On Error Resume Next
    Dim frm As Object
    For Each frm In VBA.UserForms
        If StrComp(frm.Name, "UserForm7", vbTextCompare) = 0 Then
            Unload frm
            Exit For
        End If
    Next frm
    ReleaseGlobalLock
    On Error GoTo 0
End Sub

' Resolve the visible Reading Pane reply editor. GetInspector.WordEditor is a
' different document for inline replies, so callers must use this editor.
Public Function TryGetActiveInlineReply(ByRef replyExplorer As Outlook.explorer, _
                                        ByRef replyMail As Outlook.MailItem, _
                                        ByRef replyWordEditor As Object, _
                                        ByRef inlineReplyFound As Boolean, _
                                        ByRef inlineProbeFailed As Boolean) As Boolean
    Dim activeResponse As Object
    Dim outlookMajor As Long
    Dim versionParts() As String
    On Error GoTo ErrHandler

    Set replyExplorer = Nothing
    Set replyMail = Nothing
    Set replyWordEditor = Nothing
    inlineReplyFound = False
    inlineProbeFailed = False
    TryGetActiveInlineReply = False

    If TypeName(Application.ActiveWindow) <> "Explorer" Then Exit Function
    versionParts = Split(Application.Version, ".")
    outlookMajor = CLng(versionParts(0))
    If outlookMajor < 15 Then Exit Function

    Set replyExplorer = Application.ActiveExplorer
    If replyExplorer Is Nothing Then Exit Function

    ' CallByName avoids a compile-time dependency on newer Outlook type libraries.
    Set activeResponse = CallByName(replyExplorer, "ActiveInlineResponse", VbGet)
    If activeResponse Is Nothing Then Exit Function
    inlineReplyFound = True
    If activeResponse.Class <> olMail Then Exit Function
    Set replyMail = activeResponse

    Set replyWordEditor = CallByName(replyExplorer, "ActiveInlineResponseWordEditor", VbGet)
    If replyWordEditor Is Nothing Then Exit Function

    TryGetActiveInlineReply = True
    Exit Function

ErrHandler:
    Debug.Print "TryGetActiveInlineReply: " & Err.Description
    inlineProbeFailed = True
    Set replyWordEditor = Nothing
    If Not inlineReplyFound Then
        Set replyMail = Nothing
        Set replyExplorer = Nothing
    End If
End Function

' ============================================================================
' MAIN ENTRY POINT: OPEN TIXI REMINDER FORM (UserForm7)
' ============================================================================
'Sub Rdate_Reg()
'    On Error GoTo ErrHandler
'
'    Dim objInspector As Outlook.inspector
'    Dim objExplorer As Outlook.explorer
'    Dim activeItem As Object
'    Dim objMail As Outlook.MailItem
'    Dim inlineWordEditor As Object
'    Dim inlineReplyFound As Boolean
'    Dim inlineProbeFailed As Boolean
'    Dim lockAcquired As Boolean
'    Dim ownerCaption As String
'
'    Set objInspector = Application.ActiveInspector
'
'    If Not objInspector Is Nothing Then
'        Set activeItem = objInspector.CurrentItem
'        If Not activeItem Is Nothing Then
'            If activeItem.Class = olMail Then Set objMail = activeItem
'        End If
'        ownerCaption = objInspector.Caption
'    ElseIf TryGetActiveInlineReply(objExplorer, objMail, inlineWordEditor, inlineReplyFound, inlineProbeFailed) Then
'        ownerCaption = "Reading Pane - " & objMail.Subject
'    ElseIf inlineReplyFound Or inlineProbeFailed Then
'        MsgBox "The Reading Pane response is open or could not be inspected. Use a separate Outlook reply window instead.", vbExclamation
'        Exit Sub
'    Else
'        MsgBox "Open a draft in its own window, or start Reply/Reply All in the Reading Pane before opening the reminder form.", vbExclamation
'        Exit Sub
'    End If
'
'    If objMail Is Nothing Then
'        MsgBox "The active Outlook item is not an email.", vbExclamation
'        Exit Sub
'    End If
'
'    If m_IsFormOpen Then
'        If objMail Is m_email Then
'            MsgBox "Cannot open the vba form with same Subject or double click!" & vbCrLf & vbCrLf & _
'                   "Subject: [" & m_CurrentOwnerCaption & "]" & vbCrLf & vbCrLf & _
'                   "Please find the form out and use it directly or closed it and re-open it by the email you want.", vbCritical, "System lock"
'        Else
'            MsgBox "Cannot open the form!" & vbCrLf & vbCrLf & _
'                   "The form would be used by another email:" & vbCrLf & _
'                   "[" & m_CurrentOwnerCaption & "]" & vbCrLf & vbCrLf & _
'                   "Please try to finish that email and then try again.", vbCritical, "System lock"
'        End If
'        Exit Sub
'    End If
'
'    m_IsFormOpen = True
'    lockAcquired = True
'    m_CurrentOwnerCaption = ownerCaption
'    Set m_email = objMail
'    If objInspector Is Nothing Then
'        m_UsingInlineReply = True
'        Set m_InlineWordEditor = inlineWordEditor
'    Else
'        m_UsingInlineReply = False
'        Set m_InlineWordEditor = Nothing
'    End If
'    Set UserForm7.m_TargetMail = objMail
'    UserForm7.ShowWithContext
'
'    Exit Sub
'
'ErrHandler:
'    Debug.Print "Rdate_Reg: Error occurred: " & Err.Description
'    MsgBox "Error opening reminder form: " & Err.Description, vbCritical, "Reminder Form Error"
'    If lockAcquired Then ReleaseGlobalLock
'    Exit Sub
'End Sub

' ============================================================================
' MAIN ENTRY POINT: OPEN TIXI REMINDER FORM (UserForm7)
' ============================================================================
Sub Rdate_Reg()
    On Error GoTo ErrHandler

    Dim objInspector As Outlook.inspector
    Dim objExplorer As Outlook.explorer
    Dim activeItem As Object
    Dim objMail As Outlook.MailItem
    Dim inlineWordEditor As Object
    Dim inlineReplyFound As Boolean
    Dim inlineProbeFailed As Boolean
    Dim lockAcquired As Boolean
    Dim ownerCaption As String

    ' 1. Check ActiveWindow (not ActiveInspector) so background windows don't hijack inline replies
    If TypeOf Application.ActiveWindow Is Outlook.inspector Then
        Set objInspector = Application.ActiveWindow
        Set activeItem = objInspector.CurrentItem
        If Not activeItem Is Nothing Then
            If activeItem.Class = olMail Then Set objMail = activeItem
        End If
        ownerCaption = objInspector.Caption
    ElseIf TryGetActiveInlineReply(objExplorer, objMail, inlineWordEditor, inlineReplyFound, inlineProbeFailed) Then
        ownerCaption = "Reading Pane - " & IIf(Len(Trim$(objMail.Subject)) > 0, objMail.Subject, "(No Subject)")
    ElseIf inlineReplyFound Or inlineProbeFailed Then
        MsgBox "The Reading Pane response is open or could not be inspected. Use a separate Outlook reply window instead.", vbExclamation
        Exit Sub
    Else
        MsgBox "Open a draft in its own window, or start Reply/Reply All in the Reading Pane before opening the reminder form.", vbExclamation
        Exit Sub
    End If

    If objMail Is Nothing Then
        MsgBox "The active Outlook item is not an email.", vbExclamation
        Exit Sub
    End If

    ' 2. Reject received/sent emails opened in read-only Inspector windows
    If objMail.Sent Then
        MsgBox "This email has already been sent or received. Open a draft or reply window before opening the reminder form.", vbExclamation
        Exit Sub
    End If

    ' 3. Auto-recover if m_IsFormOpen got stuck True after an error or IDE reset
    If m_IsFormOpen Then
        If Not IsFormLoaded("UserForm7") Then
            ReleaseGlobalLock
        End If
    End If

    ' 4. Safely compare emails by EntryID/properties instead of COM pointer identity
    If m_IsFormOpen Then
        If IsSameMailItem(objMail, m_email) Then
            MsgBox "Cannot open the VBA form with the same email or double-click!" & vbCrLf & vbCrLf & _
                   "Subject: [" & m_CurrentOwnerCaption & "]" & vbCrLf & vbCrLf & _
                   "Please locate the open form and use it directly, or close it and re-open it from your email.", vbCritical, "System lock"
        Else
            MsgBox "Cannot open the form!" & vbCrLf & vbCrLf & _
                   "The form is currently in use by another email:" & vbCrLf & _
                   "[" & m_CurrentOwnerCaption & "]" & vbCrLf & vbCrLf & _
                   "Please finish that email and try again.", vbCritical, "System lock"
        End If
        Exit Sub
    End If

    m_IsFormOpen = True
    lockAcquired = True
    m_CurrentOwnerCaption = ownerCaption
    Set m_email = objMail

    If objInspector Is Nothing Then
        m_UsingInlineReply = True
        Set m_InlineWordEditor = inlineWordEditor
    Else
        m_UsingInlineReply = False
        Set m_InlineWordEditor = Nothing
    End If

    Set UserForm7.m_TargetMail = objMail
    UserForm7.AttachDraftWatcher objMail, objInspector, objExplorer
    UserForm7.ShowWithContext

    Exit Sub

ErrHandler:
    Debug.Print "Rdate_Reg: Error " & Err.Number & " - " & Err.Description
    MsgBox "Error opening reminder form: " & Err.Description, vbCritical, "Reminder Form Error"
    If lockAcquired Then ReleaseGlobalLock
End Sub

Private Function IsFormLoaded(ByVal formName As String) As Boolean
    Dim frm As Object
    For Each frm In VBA.UserForms
        If StrComp(frm.Name, formName, vbTextCompare) = 0 Then
            IsFormLoaded = True
            Exit Function
        End If
    Next frm
End Function
'******************************

'Private Function IsSameMailItem(ByVal mailA As Outlook.MailItem, ByVal mailB As Outlook.MailItem) As Boolean
'    On Error GoTo CleanExit
'    If mailA Is Nothing Or mailB Is Nothing Then Exit Function
'
'    Dim idA As String, idB As String
'    idA = mailA.entryID
'    idB = mailB.entryID
'
'    If Len(idA) > 0 And Len(idB) > 0 Then
'        IsSameMailItem = (StrComp(idA, idB, vbBinaryCompare) = 0)
'    ElseIf Len(idA) = 0 And Len(idB) = 0 Then
'        ' Fallback for brand-new unsaved drafts that do not have an EntryID yet
'        IsSameMailItem = (mailA.Subject = mailB.Subject) And _
'                         (mailA.To = mailB.To) And _
'                         (mailA.CC = mailB.CC) And _
'                         (mailA.Size = mailB.Size)
'    End If
'
'CleanExit:
'    ' Returns False safely if mailB was closed/deleted while the form remained open
'End Function

Private Function IsSameMailItem(ByVal mailA As Outlook.MailItem, ByVal mailB As Outlook.MailItem) As Boolean
    On Error GoTo CleanExit
    If mailA Is Nothing Or mailB Is Nothing Then Exit Function

    Dim idA As String, idB As String
    idA = mailA.entryID
    idB = mailB.entryID

    If Len(idA) > 0 And Len(idB) > 0 Then
        IsSameMailItem = (StrComp(idA, idB, vbBinaryCompare) = 0)
    Else
        ' Fallback when an inline reply has not yet auto-saved (or auto-saved mid-session)
        IsSameMailItem = (mailA.ConversationID = mailB.ConversationID) And _
                         (mailA.Subject = mailB.Subject) And _
                         (mailA.To = mailB.To) And _
                         (mailA.CC = mailB.CC)
    End If

CleanExit:
    ' Returns False safely if mailB was closed or sent while the form remained open
End Function

' ============================================================================
' CLOSE TIXI FUNCTION
' ============================================================================
' Function to close TIXI by pasting "TIXI done" text at cursor position in the editing email body
' Supports both email editing windows (Inspector) and main Outlook window (Explorer)
Public Sub CloseTIXI()
    On Error GoTo ErrHandler

    Dim olInspector As Outlook.inspector
    Dim olExplorer As Outlook.explorer
    Dim olItem As Object
    Dim olSelection As Outlook.Selection
    Dim tixiDoneText As String
    Dim textInserted As Boolean
    Dim activeWindowType As String
    Dim wordRange As Object
    Dim inlineMail As Outlook.MailItem
    Dim inlineWordEditor As Object
    Dim inlineReplyFound As Boolean
    Dim inlineProbeFailed As Boolean
    Dim inlineSelection As Object
    Dim inlineParagraph As Object
    Dim inlineParagraphText As String
    Dim inlineParagraphTextWithoutMark As String

    Debug.Print "=== CloseTIXI STARTED ==="

    ' Prepare the TIXI done text
    tixiDoneText = "TIXI Done"
    textInserted = False

    ' Determine which window is active
    activeWindowType = TypeName(Application.ActiveWindow)
    Debug.Print "Active window type: " & activeWindowType

    
    ' Handle Inspector mode (email editing window)
    If activeWindowType = "Inspector" Then
        Debug.Print "Inspector mode detected"
        Set olInspector = Application.ActiveInspector

        If Not olInspector Is Nothing Then
            Set olItem = olInspector.CurrentItem

            If Not olItem Is Nothing And olItem.Class = olMail Then
                Debug.Print "Inspector mode: Email item found"

                ' Try to insert text at cursor position using WordEditor
                On Error Resume Next
                If olInspector.IsWordMail And olInspector.EditorType = olEditorWord Then
                    Debug.Print "Email uses Word editor, inserting text at cursor position"
                    ' Check if cursor has text on the current line before it
                    Dim wordSelection As Object
                    Dim wordParagraph As Object
                    Set wordSelection = olInspector.WordEditor.Application.Selection

                    ' Get the paragraph containing the cursor
                    Set wordParagraph = wordSelection.Paragraphs(1)
                    Dim paragraphText As String
                    paragraphText = wordParagraph.Range.Text
                    Debug.Print "Current paragraph text: [" & paragraphText & "]"
                    Debug.Print "Paragraph text length: " & Len(paragraphText)

                    ' Remove the paragraph mark (last character) and check if there's actual text
                    Dim paragraphTextWithoutMark As String
                    If Len(paragraphText) > 0 Then
                        paragraphTextWithoutMark = Left(paragraphText, Len(paragraphText) - 1)
                    Else
                        paragraphTextWithoutMark = ""
                    End If
                    Debug.Print "Text without paragraph mark: [" & paragraphTextWithoutMark & "]"
                    Debug.Print "Trimmed text length: " & Len(Trim(paragraphTextWithoutMark))

                    ' If there's non-whitespace text in the paragraph (excluding the paragraph mark), create a new line first
                    If Len(Trim(paragraphTextWithoutMark)) > 0 Then
                        Debug.Print "Paragraph has text, inserting new line first"
                        wordSelection.TypeText vbCrLf
                    Else
                        Debug.Print "Paragraph is empty, inserting text directly"
                    End If

                    ' Insert text at cursor position
                    wordSelection.TypeText tixiDoneText & vbCrLf
                    Debug.Print "Text inserted at cursor position using WordEditor"

                    ' Apply formatting to the inserted text (bold and 16pt)
                    Set wordRange = wordSelection.Range
                    wordRange.MoveStart 1, -(Len(tixiDoneText) + 1)  ' Move back to start of inserted text
                    wordRange.MoveEnd 1, -1  ' Exclude the line break

                    ' Make the text bold and 16pt font size
                    With wordRange.Font
                        .Bold = True
                        .Size = 16
                    End With
                    Debug.Print "Applied bold and 16pt formatting to: " & tixiDoneText

                    ' Save the item to persist the changes from WordEditor to the Outlook item
                    olItem.Save
                    Debug.Print "Email item saved after cursor position insertion"
                    textInserted = True
                End If
                On Error GoTo ErrHandler
            End If
        End If

    ' Handle Explorer mode (main Outlook window)
    ElseIf activeWindowType = "Explorer" Then
        Debug.Print "Explorer mode detected"
        Set olExplorer = Application.ActiveExplorer

        If Not olExplorer Is Nothing Then
            Debug.Print "Active Explorer found (main Outlook window)"
            If TryGetActiveInlineReply(olExplorer, inlineMail, inlineWordEditor, inlineReplyFound, inlineProbeFailed) Then
                Debug.Print "Explorer mode: Reading Pane inline reply found"
                Set olItem = inlineMail
                Set inlineSelection = inlineWordEditor.Application.Selection
                Set inlineParagraph = inlineSelection.Paragraphs(1)
                inlineParagraphText = inlineParagraph.Range.Text

                If Len(inlineParagraphText) > 0 Then
                    inlineParagraphTextWithoutMark = Left(inlineParagraphText, Len(inlineParagraphText) - 1)
                Else
                    inlineParagraphTextWithoutMark = ""
                End If

                If Len(Trim(inlineParagraphTextWithoutMark)) > 0 Then
                    inlineSelection.TypeText vbCrLf
                End If
                inlineSelection.TypeText tixiDoneText & vbCrLf

                Set wordRange = inlineSelection.Range
                wordRange.MoveStart 1, -(Len(tixiDoneText) + 1)
                wordRange.MoveEnd 1, -1
                With wordRange.Font
                    .Bold = True
                    .Size = 16
                End With

                olItem.Save
                textInserted = True
            ElseIf inlineReplyFound Or inlineProbeFailed Then
                MsgBox "The Reading Pane response is open or could not be inspected. Use a separate Outlook reply window instead.", vbExclamation
                Exit Sub
            Else
                Set olSelection = olExplorer.Selection

                If olSelection.count > 0 Then
                    Set olItem = olSelection.item(1)

                    If Not olItem Is Nothing And olItem.Class = olMail Then
                        Debug.Print "Explorer mode: Email item found from selection"
                        If olItem.Sent = False Then
                            Debug.Print "Explorer mode: Email is a draft (unsent)"
                            ' The fallback below prepends the text to a selected draft.
                        Else
                        Debug.Print "Explorer mode: Email is received (sent=true), need to open in Inspector to edit"
                        ' Open the email in an Inspector window
                        On Error Resume Next
                        Set olInspector = olItem.GetInspector
                        If olInspector Is Nothing Then
                            olItem.Display
                            Set olInspector = olItem.GetInspector
                        End If
                        On Error GoTo ErrHandler

                        If Not olInspector Is Nothing Then
                            Debug.Print "Explorer mode: Opened email in Inspector"
                            ' Now try to insert at cursor position using WordEditor
                            On Error Resume Next
                            If olInspector.IsWordMail And olInspector.EditorType = olEditorWord Then
                                Debug.Print "Email uses Word editor, inserting text at cursor position"
                                ' Check if cursor has text on the current line before it
                                Dim wordSelection2 As Object
                                Dim wordParagraph2 As Object
                                Set wordSelection2 = olInspector.WordEditor.Application.Selection

                                ' Get the paragraph containing the cursor
                                Set wordParagraph2 = wordSelection2.Paragraphs(1)
                                Dim paragraphText2 As String
                                paragraphText2 = wordParagraph2.Range.Text
                                Debug.Print "Current paragraph text: [" & paragraphText2 & "]"
                                Debug.Print "Paragraph text length: " & Len(paragraphText2)

                                ' Remove the paragraph mark (last character) and check if there's actual text
                                Dim paragraphTextWithoutMark2 As String
                                If Len(paragraphText2) > 0 Then
                                    paragraphTextWithoutMark2 = Left(paragraphText2, Len(paragraphText2) - 1)
                                Else
                                    paragraphTextWithoutMark2 = ""
                                End If
                                Debug.Print "Text without paragraph mark: [" & paragraphTextWithoutMark2 & "]"
                                Debug.Print "Trimmed text length: " & Len(Trim(paragraphTextWithoutMark2))

                                ' If there's non-whitespace text in the paragraph (excluding the paragraph mark), create a new line first
                                If Len(Trim(paragraphTextWithoutMark2)) > 0 Then
                                    Debug.Print "Paragraph has text, inserting new line first"
                                    wordSelection2.TypeText vbCrLf
                                Else
                                    Debug.Print "Paragraph is empty, inserting text directly"
                                End If

                                ' Insert text at cursor position
                                wordSelection2.TypeText tixiDoneText & vbCrLf
                                Debug.Print "Text inserted at cursor position using WordEditor"

                                ' Apply formatting to the inserted text (bold and 16pt)
                                Set wordRange = wordSelection2.Range
                                wordRange.MoveStart 1, -(Len(tixiDoneText) + 1)  ' Move back to start of inserted text
                                wordRange.MoveEnd 1, -1  ' Exclude the line break

                                ' Make the text bold and 16pt font size
                                With wordRange.Font
                                    .Bold = True
                                    .Size = 16
                                End With
                                Debug.Print "Applied bold and 16pt formatting to: " & tixiDoneText

                                ' Save the item to persist the changes from WordEditor to the Outlook item
                                olItem.Save
                                Debug.Print "Email item saved after cursor position insertion"
                                textInserted = True
                            End If
                            On Error GoTo ErrHandler
                        Else
                            Debug.Print "ERROR: Could not open email in Inspector"
                            Exit Sub
                        End If
                    End If
                    End If
                Else
                    Debug.Print "ERROR: No email selected in Explorer"
                    Exit Sub
                End If
            End If
        Else
            Debug.Print "ERROR: No active Explorer found"
            Exit Sub
        End If
    Else
        Debug.Print "ERROR: Reply eamil window not found!."
        Exit Sub
    End If

    ' If we have an item and haven't already inserted at cursor position, add the TIXI done text to the body
    ' (Skip body modification if we already inserted at cursor position in Inspector mode)
    If Not olItem Is Nothing And olItem.Class = olMail And Not textInserted Then
        On Error Resume Next
        If olItem.BodyFormat = olFormatHTML Then
            Debug.Print "Email is in HTML format"
            ' Create a simple HTML paragraph with the TIXI done text
            Dim htmlContent As String
            htmlContent = "<p style='font-family:Calibri'>" & tixiDoneText & "</p>"
            olItem.HTMLBody = htmlContent & olItem.HTMLBody
            Debug.Print "Added TIXI done text to HTML body"
            textInserted = True
        Else
            Debug.Print "Email is in plain text format"
            ' For plain text emails, prepend to Body
            olItem.body = tixiDoneText & vbCrLf & vbCrLf & olItem.body
            Debug.Print "Added TIXI done text to plain text body"
            textInserted = True
        End If
        On Error GoTo ErrHandler
    End If

    If textInserted Then
        Debug.Print "=== CloseTIXI COMPLETED successfully ==="
        ' MsgBox "TIXI done text has been added to the email.", vbInformation, "TIXI Closed"
    Else
        Debug.Print "=== CloseTIXI FAILED: Could not insert text ==="
    End If

    Exit Sub

ErrHandler:
    Debug.Print "ERROR in CloseTIXI: " & Err.Description
    MsgBox "Could not add TIXI Done: " & Err.Description, vbExclamation, "TIXI Close Error"
    Exit Sub
End Sub


Sub ForceSaveOTM()
    ' Forces Outlook to save all dirty application settings, including VBA
    Application.Session.CurrentUser.Application.Explorers.item(1).Activate
    On Error Resume Next
    Application.Quit
End Sub

