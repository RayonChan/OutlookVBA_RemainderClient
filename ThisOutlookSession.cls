VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisOutlookSession"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Application_Startup()
    ' Pre-load HK public holidays so the calendar picker can colour them red immediately.
    ' LoadPublicHolidays is defined in client.bas and populates the global gPublicHolidays
    ' collection. IsPublicHoliday also lazy-loads on first call, so this is just an
    ' optimisation to avoid the API fetch on the first calendar open.
    On Error Resume Next
    Call LoadPublicHolidays
    If Err.Number <> 0 Then
        Debug.Print "Application_Startup: LoadPublicHolidays error: " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
End Sub


