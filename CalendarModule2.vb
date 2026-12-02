Option Explicit

Public Sub ShowCalendar()
    If TypeName(Selection) = "Range" Then
        CalendarControlUserForm1.Show
    End If
    
End Sub

Public Sub AddContextMenu()
    'Dim cb As CommandBar
    'Dim btn As CommandBarButton
    
    'On Error Resume Next
    'Set cb = Application.CommandBars("Cell")
    
    'cb.Controls("カレンダーから日付入力").Delete
    
    'Set btn = cb.Controls.Add(Type:=msoControlButton, Before:=1, Temporary:=True)
    'With btn
        '.Caption = "カレンダーから日付入力"
        '.FaceId = 125
        '.OnAction = "ShowCalendar"
    'End With
    'On Error GoTo 0
End Sub
