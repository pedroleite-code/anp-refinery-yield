Attribute VB_Name = "modStaging"
Option Explicit

Private Const FIRST_YEAR As Long = 2016

Public Sub LoadProductionStaging()

    Dim projectRoot As String
    Dim filePath As String
    Dim stream As Object
    Dim content As String
    Dim lines() As String
    Dim fields() As String
    Dim ws As Worksheet
    Dim i As Long
    Dim outRow As Long
    Dim outData() As Variant
    Dim monthNum As Long

    projectRoot = Left(ThisWorkbook.Path, InStrRev(ThisWorkbook.Path, "\") - 1)
    filePath = projectRoot & "\data\raw\producao-derivados-petroleo-por-refinaria-m3-1990-2025.csv"

    ' Read the file as UTF-8
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2              ' text
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    content = stream.ReadText
    stream.Close
    
    lines = Split(content, vbCrLf)
    
    ReDim outData(1 To UBound(lines) + 1, 1 To 7)

    fields = Split(lines(0), ";")
    outData(1, 1) = fields(0)        ' year
    outData(1, 2) = fields(1)        ' month
    outData(1, 3) = "MONTH_NUM"      ' added column
    outData(1, 4) = fields(2)        ' state
    outData(1, 5) = fields(3)        ' refinery
    outData(1, 6) = fields(4)        ' product
    outData(1, 7) = fields(5)        ' output
    outRow = 1
    
        For i = 1 To UBound(lines)
        If Len(lines(i)) > 0 Then
            fields = Split(lines(i), ";")
            If CLng(fields(0)) >= FIRST_YEAR Then
                monthNum = MonthNumber(fields(1))
                If monthNum = 0 Then
                    MsgBox "Unknown month '" & fields(1) & "' in line " & (i + 1), vbCritical
                    Exit Sub
                End If
                outRow = outRow + 1
                outData(outRow, 1) = CLng(fields(0))
                outData(outRow, 2) = fields(1)
                outData(outRow, 3) = monthNum
                outData(outRow, 4) = fields(2)
                outData(outRow, 5) = fields(3)
                outData(outRow, 6) = fields(4)
                outData(outRow, 7) = Val(Replace(fields(5), ",", "."))
            End If
        End If
Next i

    Set ws = ThisWorkbook.Worksheets("StgProduction")
    ws.Cells.ClearContents
    ws.Range("A1").Resize(outRow, 7).Value = outData
    MsgBox (outRow - 1) & " rows loaded.", vbInformation

End Sub

Private Function MonthNumber(ByVal monthText As String) As Long
    Select Case monthText
        Case "JAN": MonthNumber = 1
        Case "FEV": MonthNumber = 2
        Case "MAR": MonthNumber = 3
        Case "ABR": MonthNumber = 4
        Case "MAI": MonthNumber = 5
        Case "JUN": MonthNumber = 6
        Case "JUL": MonthNumber = 7
        Case "AGO": MonthNumber = 8
        Case "SET": MonthNumber = 9
        Case "OUT": MonthNumber = 10
        Case "NOV": MonthNumber = 11
        Case "DEZ": MonthNumber = 12
        Case Else: MonthNumber = 0
    End Select
End Function
