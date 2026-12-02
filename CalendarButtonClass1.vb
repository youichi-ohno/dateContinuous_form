Option Explicit

Public pCurrentDate As Date

Public Property Get commandButtonB() As Date
    commamdButtonB = pCurrentDate
End Property

Public Property Let commandButtonB(ByVal aDate As Date)
    If Len(aDate) = 0 Or aDate = Nothing Then
    Else
       pCurrentDate = aDate
    End If
End Property

Public Property Get commandButtonP() As Date
    commamdButtonP = pCurrentDate
End Property

Public Property Let commandButtonP(ByVal aDate As Date)
    If Len(aDate) = 0 Or aDate = Nothing Then
    Else
        pCurrentDate = aDate
    End If
End Property



