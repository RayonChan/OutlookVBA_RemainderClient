Attribute VB_Name = "client"

' ============================================================================
' PUBLIC HOLIDAY CACHE  (common to client and server)
' Populated once at Application_Startup via LoadPublicHolidays.
' Accessible from CalendarForm1, UserForm7, and server modules.
' ============================================================================

' Start to add global lock for reminder on 20261005
Private m_IsFormOpen As Boolean      ' Gobal lock flag
Public m_CurrentOwnerCaption As String ' indicate which current email use this form
Public m_email As Outlook.MailItem   'indicator the email


' end to global lock for reminder on 20261005

Public gPublicHolidays As Collection

' Fetch HK public holidays from 1823.gov.hk iCal JSON API.
Public Sub LoadPublicHolidays()
    Debug.Print "=== LoadPublicHolidays STARTED ==="
    Set gPublicHolidays = New Collection
    On Error Resume Next
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    If http Is Nothing Then
        Debug.Print "LoadPublicHolidays: ERROR - WinHttpRequest unavailable"
        On Error GoTo 0
        Exit Sub
    End If
    Debug.Print "LoadPublicHolidays: Sending GET " & "https://www.1823.gov.hk/common/ical/en.json"
    http.Open "GET", "https://www.1823.gov.hk/common/ical/en.json", False
    http.SetTimeouts 5000, 5000, 10000, 10000
    http.Send
    Dim responseText As String
    responseText = http.responseText
    Dim httpStatus As Long
    httpStatus = http.Status
    On Error GoTo 0
    Debug.Print "LoadPublicHolidays: HTTP status=" & httpStatus & ", response length=" & Len(responseText)
    If Len(responseText) = 0 Then
        Debug.Print "LoadPublicHolidays: ERROR - Empty response from API"
        Exit Sub
    End If
    ' Extract all dtstart date strings: "dtstart":["YYYYMMDD"]
    Dim regex As Object
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.pattern = """dtstart""\s*:\s*\[\s*""(\d{8})"""
    Dim matches As Object
    Set matches = regex.Execute(responseText)
    Debug.Print "LoadPublicHolidays: Regex matched " & matches.count & " date entries"
    Dim m As Object
    For Each m In matches
        Dim rawDate As String
        rawDate = m.SubMatches(0)  ' "YYYYMMDD"
        Dim fmtDate As String
        fmtDate = Left(rawDate, 4) & "/" & Mid(rawDate, 5, 2) & "/" & Right(rawDate, 2)
        On Error Resume Next
        gPublicHolidays.Add fmtDate
        On Error GoTo 0
        Debug.Print "LoadPublicHolidays: Added " & fmtDate
    Next m
    Debug.Print "LoadPublicHolidays: Total loaded=" & gPublicHolidays.count & " public holidays"
    Debug.Print "=== LoadPublicHolidays COMPLETED ==="
End Sub

' Return True if d falls on a HK public holiday.
Public Function IsPublicHoliday(d As Date) As Boolean
    IsPublicHoliday = False
    If gPublicHolidays Is Nothing Then
        Debug.Print "IsPublicHoliday: gPublicHolidays is Nothing - triggering lazy load"
        Call LoadPublicHolidays
    End If
    If gPublicHolidays Is Nothing Then
        Debug.Print "IsPublicHoliday: gPublicHolidays still Nothing after load - returning False"
        Exit Function
    End If
    Dim dateStr As String
    dateStr = Format(d, "YYYY/MM/DD")
    Debug.Print "IsPublicHoliday: Checking " & dateStr & " against " & gPublicHolidays.count & " holidays"
    Dim item As Variant
    For Each item In gPublicHolidays
        If item = dateStr Then
            Debug.Print "IsPublicHoliday: MATCH found for " & dateStr
            IsPublicHoliday = True
            Exit Function
        End If
    Next item
    Debug.Print "IsPublicHoliday: No match for " & dateStr
End Function

' Release the window lock when the form close
Public Sub ReleaseGlobalLock()
    m_IsFormOpen = False
    m_CurrentOwnerCaption = ""
End Sub

' ============================================================================

Sub Rdate_Reg()
    On Error GoTo ErrHandler
    
    'Start to add global lock on 20261005
    Dim objInspector As Outlook.inspector
    Dim objMail As Outlook.MailItem
    Set objInspector = Application.ActiveInspector
    
    ' Check draft email window is open or not
    If objInspector Is Nothing Then
        MsgBox "Please open the draft email window first!", vbExclamation
        Exit Sub
    End If
    
    ' [Core check] Check the window form is already openned or not
    If m_IsFormOpen Then
        MsgBox "Cannot open the form!" & vbCrLf & vbCrLf & _
               "The form would be used by another email:" & vbCrLf & _
               "[" & m_CurrentOwnerCaption & "]" & vbCrLf & vbCrLf & _
               "Please try to finish that email and then try again.", vbCritical, "System lock"
        Exit Sub
    End If
    
    ' --- After check, start the global lock and open the form window ---
    m_IsFormOpen = True
    m_CurrentOwnerCaption = objInspector.Caption
    
    
    ' Build a new window form
    'Set m_ActiveForm = New UserForm7
    'm_ActiveForm.TargetMailCaption = objInspector.Caption
    
    ' Display the form and attach to the email window
    'm_ActiveForm.ShowWithContext
    'm_ActiveForm.Show vbModeless
    'm_ActiveForm.AttachToMailWindow
    
    'End to to add global lock on 20261005
      
    ' start of Org code to call the userForm7
    ' Use the new ShowWithContext method to capture triggering window and show form
    
    Set m_email = objInspector.CurrentItem
    Set UserForm7.m_TargetMail = objInspector.CurrentItem
    UserForm7.ShowWithContext
        
    
    ' End of Org code to call the userForm7

    Exit Sub

ErrHandler:
    Debug.Print "Rdate_Reg: Error occurred: " & Err.Description
    MsgBox "Error opening reminder form: " & Err.Description, vbCritical, "Reminder Form Error"
    m_IsFormOpen = False
    Exit Sub
End Sub



' ========== CLOSE TIXI FUNCTION ==========

' Function to close TIXI by pasting "TIXI done" text at cursor position in the editing email body
' Supports both email editing windows (Inspector) and main Outlook window (Explorer)
Public Sub CloseTIXI()
    On Error GoTo ErrHandler

    Dim olInspector As Outlook.inspector
    Dim olExplorer As Outlook.Explorer
    Dim olItem As Object
    Dim olSelection As Outlook.Selection
    Dim tixiDoneText As String
    Dim textInserted As Boolean
    Dim activeWindowType As String
    Dim wordRange As Object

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
            Set olSelection = olExplorer.Selection

            If olSelection.count > 0 Then
                Set olItem = olSelection.item(1)

                If Not olItem Is Nothing And olItem.Class = olMail Then
                    Debug.Print "Explorer mode: Email item found from selection"
                    ' Check if this is a draft email (unsent)
                    ' For received emails, we need to open them in an Inspector to edit
                    If olItem.Sent = False Then
                        Debug.Print "Explorer mode: Email is a draft (unsent)"
                        ' In Explorer mode with draft, we can prepend to body (no cursor position)
                        textInserted = True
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
            olItem.htmlBody = htmlContent & olItem.htmlBody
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
    ' MsgBox "Error closing TIXI: " & Err.Description, vbCritical, "TIXI Close Error"
    Exit Sub
End Sub


