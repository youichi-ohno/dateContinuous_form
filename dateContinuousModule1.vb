Option Explicit

Sub dateContinuous(dateStart As Date, dateEnd As Date, location As Range)
    'Dim dateStart As Date
    'Dim dateEnd As Date
    Dim i As Long
    'Dim location As Range
    Dim ws As Worksheet
    Dim wb As Workbook
    Dim sheetName As String
    
    
    Dim incrementEnd As Integer
    
    
    '*********************************************
    '*********************************************
    'ここから*************************************
    
    '開始日付を指定してください【（xxxx,xx,xx）の形式で指定してください】
    dateStart = DateSerial(2026, 9, 1)
    
    
    '印字するワークシートを指定してください
    Set ws = Worksheets("Sheet1")
    
    '終了日付を指定してください【（xxxx,xx,xx）の形式で指定してください】
    dateEnd = DateSerial(2026, 9, 3)
    
    '印字したい場所と日付の表示形式を指定してください
    Set location = Workbooks("test.xlsx").Worksheets("Sheet1").Range("a1")
    location.NumberFormatLocal = "yyyy年m月d日"
    
    'ここまで
    '*********************************************
    '*********************************************
    '*********************************************
    
    Dim diff As Long
    
    diff = DateDiff("d", dateStart, dateEnd)
    
    For i = 0 To diff
        location.Value = dateStart
        ws.PrintOut
        
        dateStart = dateStart + 1
    Next i
    
End Sub
