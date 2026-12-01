'==============================================================================
' ThisWorkbook (YangiAlifbo.xlam) - starts the application event handler.
'==============================================================================
Option Explicit

Private mEvents As clsAppEvents

Private Sub Workbook_Open()
    On Error Resume Next
    Set mEvents = New clsAppEvents
    Set mEvents.App = Application
    EnsureAppData
End Sub
