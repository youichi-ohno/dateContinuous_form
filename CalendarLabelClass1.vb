Option Explicit

Public pDate As Date

Public Property Get labelDating() As Date
    labelDating = pDating
End Property

Public Property Let labelDating(ByVal aDate As Date)
    If Len(aDate) = 0 Or aDate = Nothing Then
    
    Else
        pDating = aDate
    End If
End Property
