Attribute VB_Name = "modLookup"
Option Explicit

Public Sub LoadRefineryLookup()
    Dim content As String
    Dim lines() As String
    Dim fields() As String
    Dim ws As Worksheet
    Dim i As Long, j As Long
    Dim outRow As Long

    content = ReadUtf8File(GetProjectRoot() & "\data\reference\refinery_lookup.csv")

    lines = Split(content, vbCrLf)
    
    Set ws = ThisWorkbook.Worksheets("RefineryLookup")
    ws.Cells.ClearContents
    
    outRow = 1
    For i = 0 To UBound(lines)
        If Len(lines(i)) > 0 Then
            fields = Split(lines(i), ";")
            For j = 0 To UBound(fields)
                ws.Cells(outRow, j + 1).Value = fields(j)
            Next j
            outRow = outRow + 1
        End If
    Next i
    MsgBox (outRow - 1) & " rows loaded.", vbInformation
              
End Sub
