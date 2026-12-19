Attribute VB_Name = "modLookup"
Option Explicit

Public Sub LoadRefineryLookup()
    Dim projectRoot As String
    Dim filePath As String
    Dim stream As Object
    Dim content As String
    Dim lines() As String
    Dim fields() As String
    Dim ws As Worksheet
    Dim i As Long, j As Long
    Dim outRow As Long

    projectRoot = Left(ThisWorkbook.Path, InStrRev(ThisWorkbook.Path, "\") - 1)
    filePath = projectRoot & "\data\reference\refinery_lookup.csv"

    ' Read the file as UTF-8
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2              ' text
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    content = stream.ReadText
    stream.Close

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
