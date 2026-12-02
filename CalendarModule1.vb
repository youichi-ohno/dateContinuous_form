Option Explicit

Public ctrlArrayLabel(1 To 42) As MSForms.Label
Public objLabelDate(1 To 42) As New CalendarLabelClass1
Public objButtonB As New CalendarButtonClass1
Public objButtonP As New CalendarButtonClass1
Public enteredDateValue As String
Public lastActiveTextBox As MSForms.TextBox


Function ctrlChange(valLabel As MSForms.Label)
    'valLabel.BackColor = RGB()
    'ctrlChange = valLabel.Name
End Function

Sub ctrlLabelRestore()
    
End Sub

Sub ctrlLabelProceed(Label As MSForms.Label, labelNo As Integer, label2DateLabel As MSForms.Control, msForm As CalendarControlUserForm1)
    Dim i As Long
    'Dim objLabelDate(1 To 42) As New Class1
    
    For i = 1 To 42
        ctrlArrayLabel(i).SpecialEffect = fmSpecialEffectRaised
        'objLabelDate(i).pDate
        
    Next i
    
    Label.SpecialEffect = fmSpecialEffectSunken

    label2DateLabel.Caption = objLabelDate(labelNo).pDate
    
    'ActiveCell.Value = CDate(objLabelDate(labelNo).pDate)
    'enteredDateValue = CDate(objLabelDate(labelNo).pDate)
    enteredDateValue = Format(objLabelDate(labelNo).pDate, "yyyy/m/d")
    
    If lastActiveTextBox.Name = "" Then
        
    ElseIf lastActiveTextBox.Name = "TextBox1Begin" Then
        dateContinuousUserForm1.TextBox1Begin.Value = enteredDateValue
    End If
    If lastActiveTextBox.Name = "TextBox2End" Then
        dateContinuousUserForm1.TextBox2End.Value = enteredDateValue
    End If
        
    Unload msForm
End Sub

Sub ctrlArrayLabelSet()
    Dim i As Long
    
    Set ctrlArrayLabel(1) = CalendarControlUserForm1.Label101
    Set ctrlArrayLabel(2) = CalendarControlUserForm1.Label102
    Set ctrlArrayLabel(3) = CalendarControlUserForm1.Label103
    Set ctrlArrayLabel(4) = CalendarControlUserForm1.Label104
    Set ctrlArrayLabel(5) = CalendarControlUserForm1.Label105
    Set ctrlArrayLabel(6) = CalendarControlUserForm1.Label106
    Set ctrlArrayLabel(7) = CalendarControlUserForm1.Label107

    
    Set ctrlArrayLabel(8) = CalendarControlUserForm1.Label108

    Set ctrlArrayLabel(9) = CalendarControlUserForm1.Label109
    Set ctrlArrayLabel(10) = CalendarControlUserForm1.Label110
    Set ctrlArrayLabel(11) = CalendarControlUserForm1.Label111
    Set ctrlArrayLabel(12) = CalendarControlUserForm1.Label112
    Set ctrlArrayLabel(13) = CalendarControlUserForm1.Label113
    Set ctrlArrayLabel(14) = CalendarControlUserForm1.Label114

    
    Set ctrlArrayLabel(15) = CalendarControlUserForm1.Label115

    Set ctrlArrayLabel(16) = CalendarControlUserForm1.Label116
    Set ctrlArrayLabel(17) = CalendarControlUserForm1.Label117
    Set ctrlArrayLabel(18) = CalendarControlUserForm1.Label118
    Set ctrlArrayLabel(19) = CalendarControlUserForm1.Label119
    Set ctrlArrayLabel(20) = CalendarControlUserForm1.Label120
    Set ctrlArrayLabel(21) = CalendarControlUserForm1.Label121

    
    Set ctrlArrayLabel(22) = CalendarControlUserForm1.Label122

    Set ctrlArrayLabel(23) = CalendarControlUserForm1.Label123
    Set ctrlArrayLabel(24) = CalendarControlUserForm1.Label124
    Set ctrlArrayLabel(25) = CalendarControlUserForm1.Label125
    Set ctrlArrayLabel(26) = CalendarControlUserForm1.Label126
    Set ctrlArrayLabel(27) = CalendarControlUserForm1.Label127
    Set ctrlArrayLabel(28) = CalendarControlUserForm1.Label128

    
    Set ctrlArrayLabel(29) = CalendarControlUserForm1.Label129

    Set ctrlArrayLabel(30) = CalendarControlUserForm1.Label130
    Set ctrlArrayLabel(31) = CalendarControlUserForm1.Label131
    Set ctrlArrayLabel(32) = CalendarControlUserForm1.Label132
    Set ctrlArrayLabel(33) = CalendarControlUserForm1.Label133
    Set ctrlArrayLabel(34) = CalendarControlUserForm1.Label134
    Set ctrlArrayLabel(35) = CalendarControlUserForm1.Label135

    
    Set ctrlArrayLabel(36) = CalendarControlUserForm1.Label136

    Set ctrlArrayLabel(37) = CalendarControlUserForm1.Label137
    Set ctrlArrayLabel(38) = CalendarControlUserForm1.Label138
    Set ctrlArrayLabel(39) = CalendarControlUserForm1.Label139
    Set ctrlArrayLabel(40) = CalendarControlUserForm1.Label140
    Set ctrlArrayLabel(41) = CalendarControlUserForm1.Label141
    Set ctrlArrayLabel(42) = CalendarControlUserForm1.Label142
    
 
    
    For i = 1 To 42
        ctrlArrayLabel(i).SpecialEffect = fmSpecialEffectRaised
    Next i
    
End Sub
