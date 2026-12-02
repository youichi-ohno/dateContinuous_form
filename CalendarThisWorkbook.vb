Option Explicit

Private Sub Workbook_Open()
    Call AddContextMenu
    Application.OnKey "^+C", "ShowCalendar"
End Sub
