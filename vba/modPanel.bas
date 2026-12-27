Attribute VB_Name = "modPanel"
Option Explicit

Public Sub RefreshPanel()
    Dim ws As Worksheet
    Dim logPath As String
    Dim lines() As String, fields() As String
    Dim i As Long, c As Long, outRow As Long
    
    On Error GoTo ErrHandler
    Set ws = ThisWorkbook.Worksheets("Panel")
    ws.Range("B9:K10").ClearContents
    
    logPath = GetProjectRoot() & "\data\processed\" & RUN_LOG
    If Dir(logPath) = "" Then Exit Sub
    
    lines = Split(ReadUtf8File(logPath), vbCrLf)
    For i = 1 To UBound(lines)
        If Len(lines(i)) > 0 Then
            fields = Split(lines(i), ";")
            ' later runs overwrite earlier ones: the last run of each dataset stays
            If fields(1) = "production" Then outRow = 9 Else outRow = 10
            For c = 0 To UBound(fields)
                ws.Cells(outRow, c + 2).Value = fields(c)
            Next c
        End If
    Next i
    Exit Sub
ErrHandler:
    MsgBox "Panel refresh failed: " & Err.Description, vbCritical
End Sub

Public Sub ClearDataSheets()
    Dim sheetName As Variant
    
    On Error GoTo ErrHandler
    For Each sheetName In Array("RefineryLookup", "StgProduction", "StgProcessing", "Report", "RefineryReport")
        ThisWorkbook.Worksheets(sheetName).Cells.ClearContents
    Next sheetName
    
ThisWorkbook.Worksheets("Panel").Range("B9:K10").ClearContents
    MsgBox "Data sheets cleared. Save the workbook before committing.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Clearing data sheets failed: " & Err.Description, vbCritical
End Sub
