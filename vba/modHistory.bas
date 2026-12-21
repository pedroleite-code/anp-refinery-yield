Attribute VB_Name = "modHistory"
Option Explicit

Private Const PRODUCTION_HISTORY As String = "history_production.csv"
Private Const PROCESSING_HISTORY As String = "history_processing.csv"

Private Function FormatVolume(ByVal volume As Double) As String
    Dim text As String
    text = Trim(Str(volume))
    If Left(text, 1) = "." Then text = "0" & text
    FormatVolume = text
End Function

Private Sub SaveHistory(ByVal sheetName As String, ByVal fileName As String)
    Dim ws As Worksheet
    Dim data As Variant
    Dim csvLines() As String
    Dim rowText As String
    Dim folderPath As String
    Dim r As Long, c As Long
    
    Set ws = ThisWorkbook.Worksheets(sheetName)
    If ws.Range("A2").Value = "" Then
        Err.Raise vbObjectError + 1006, "SaveHistory", sheetName & " is empty. Run the staging load first."
    End If
    
    data = ws.Range("A1").CurrentRegion.Value
    ReDim csvLines(1 To UBound(data, 1))
    
    For r = 1 To UBound(data, 1)
        rowText = ""
        For c = 1 To UBound(data, 2)
            If c > 1 Then rowText = rowText & ";"
            If r > 1 And c = 7 Then
                rowText = rowText & FormatVolume(data(r, c)) '  volume column
            Else
                rowText = rowText & data(r, c)
            End If
        Next c
        csvLines(r) = rowText
    Next r
    
    folderPath = GetProjectRoot() & "\data\processed"
    If Dir(folderPath, vbDirectory) = "" Then MkDir folderPath
    
    WriteUtf8File folderPath & "\" & fileName, Join(csvLines, vbCrLf) & vbCrLf
End Sub

Public Sub SaveProductionHistory()
    On Error GoTo ErrHandler
    SaveHistory "StgProduction", PRODUCTION_HISTORY
    MsgBox "Production history saved.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Saving production history failed: " & Err.Description, vbCritical
End Sub

Public Sub SaveProcessingHistory()
    On Error GoTo ErrHandler
    SaveHistory "StgProcessing", PROCESSING_HISTORY
    MsgBox "Processing history saved.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Saving processing history failed: " & Err.Description, vbCritical
End Sub

