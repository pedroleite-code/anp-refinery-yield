Attribute VB_Name = "modStaging"
Option Explicit

Private Const FIRST_YEAR As Long = 2016
Private Const PRODUCTION_FILE As String = "producao-derivados-petroleo-por-refinaria-m3-1990-2025.csv"
Private Const PROCESSING_FILE As String = "processamento-petroleo-m3-1990-2025.csv"

Private Sub StageAnpFile(ByVal filePath As String, ByVal sheetName As String)

    Dim content As String
    Dim lines() As String
    Dim fields() As String
    Dim ws As Worksheet
    Dim i As Long
    Dim outRow As Long
    Dim outData() As Variant
    Dim monthNum As Long
    
    content = ReadUtf8File(filePath)
    
    lines = Split(content, vbCrLf)
    
    ReDim outData(1 To UBound(lines) + 1, 1 To 7)

    fields = Split(lines(0), ";")
    outData(1, 1) = fields(0)        ' year
    outData(1, 2) = fields(1)        ' month
    outData(1, 3) = "MONTH_NUM"      ' added column
    outData(1, 4) = fields(2)        ' state
    outData(1, 5) = fields(3)        ' refinery
    outData(1, 6) = fields(4)        ' product or feedstock
    outData(1, 7) = fields(5)        ' volume
    outRow = 1
    
    For i = 1 To UBound(lines)
        If Len(lines(i)) > 0 Then
            fields = Split(lines(i), ";")
            If CLng(fields(0)) >= FIRST_YEAR Then
                monthNum = MonthNumber(fields(1))
                If monthNum = 0 Then
                    Err.Raise vbObjectError + 1002, "StageAnpFile", "Unknown month '" & fields(1) & "' in line " & (i + 1) & " of " & filePath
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

    Set ws = ThisWorkbook.Worksheets(sheetName)
    ws.Cells.ClearContents
    ws.Range("A1").Resize(outRow, 7).Value = outData

End Sub
Public Sub LoadProductionStaging()
    On Error GoTo ErrHandler
    StageAnpFile GetProjectRoot() & "\data\raw\" & PRODUCTION_FILE, "StgProduction"
    MsgBox "Production staging loaded.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Production staging failed: " & Err.Description, vbCritical
    
End Sub
 Public Sub LoadProcessingStaging()
    On Error GoTo ErrHandler
    StageAnpFile GetProjectRoot() & "\data\raw\" & PROCESSING_FILE, "StgProcessing"
    MsgBox "Processing staging loaded.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Processing staging failed: " & Err.Description, vbCritical
 End Sub
 Public Sub LoadProductionStagingFromFile()
    Dim filePath As Variant
    On Error GoTo ErrHandler
    filePath = Application.GetOpenFilename("CSV files (*.csv), *.csv", , "Select an ANP production file")
    If filePath = False Then Exit Sub
    StageAnpFile CStr(filePath), "StgProduction"
    MsgBox "Production staging loaded from " & filePath, vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Production staging failed: " & Err.Description, vbCritical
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
