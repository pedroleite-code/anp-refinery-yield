Attribute VB_Name = "modReport"
Option Explicit

Private Const MIN_YIELD As Double = 0.75
Private Const MAX_YIELD As Double = 1.25

Private Sub SumHistory(ByVal historyFile As String, ByVal prefix As String, ByVal names As Object, _
            ByVal repYear As Long, ByVal repMonth As Long, ByVal totals As Object)
    Dim lines() As String, fields() As String
    Dim refinery As String
    Dim rowYear As Long, rowMonth As Long, i As Long
    Dim volume As Double
    
    lines = Split(ReadUtf8File(GetProjectRoot() & "\data\processed\" & historyFile), vbCrLf)
    For i = 1 To UBound(lines)
        If Len(lines(i)) > 0 Then
            fields = Split(lines(i), ";")
            rowYear = CLng(fields(0))
            rowMonth = CLng(fields(2))
            refinery = names(fields(4))
            volume = Val(fields(6))
            
            If rowYear = repYear And rowMonth = repMonth Then
                totals(prefix & "|MONTH|" & refinery) = totals(prefix & "|MONTH|" & refinery) + volume
            End If
            If rowYear = repYear And rowMonth <= repMonth Then
                totals(prefix & "|YTD|" & refinery) = totals(prefix & "|YTD|" & refinery) + volume
            End If
            If rowYear = repYear - 1 And rowMonth = repMonth Then
                totals(prefix & "|LASTYEAR|" & refinery) = totals(prefix & "|LASTYEAR|" & refinery) + volume
            End If
        End If
    Next i
End Sub

Public Sub BuildReport()
    Dim ws As Worksheet
    Dim names As Object, totals As Object, refineries As Object
    Dim k As Variant, refinery As Variant
    Dim outData() As Variant
    Dim repYear As Long, repMonth As Long, n As Long
    Dim monthOut As Double, lastYearOut As Double, monthProc As Double
    Dim ytdOut As Double, ytdProc As Double, ratio As Double
    Dim totMonthOut As Double, totLastYear As Double, totMonthProc As Double
    Dim totYtdOut As Double, totYtdProc As Double
    Dim totBandOut As Double, totBandProc As Double
    
    On Error GoTo ErrHandler
    repYear = CLng(ThisWorkbook.Worksheets("Panel").Range("C12").Value)
    repMonth = CLng(ThisWorkbook.Worksheets("Panel").Range("C13").Value)
    
    LoadRefineryLookup
    Set names = LoadRefineryNames()
    Set totals = CreateObject("Scripting.Dictionary")
    SumHistory PRODUCTION_HISTORY, "OUT", names, repYear, repMonth, totals
    SumHistory PROCESSING_HISTORY, "PROC", names, repYear, repMonth, totals
    
    '  Unique refinery keys: two published names can share one key
    Set refineries = CreateObject("Scripting.Dictionary")
    For Each k In names.keys
        refineries(names(k)) = True
    Next k
    ReDim outData(1 To refineries.Count, 1 To 7)
    
    For Each refinery In refineries.keys
        monthOut = totals("OUT|MONTH|" & refinery)
        lastYearOut = totals("OUT|LASTYEAR|" & refinery)
        monthProc = totals("PROC|MONTH|" & refinery)
        ytdOut = totals("OUT|YTD|" & refinery)
        ytdProc = totals("PROC|YTD|" & refinery)
        
        totMonthOut = totMonthOut + monthOut
        totLastYear = totLastYear + lastYearOut
        totMonthProc = totMonthProc + monthProc
        totYtdOut = totYtdOut + ytdOut
        totYtdProc = totYtdProc + ytdProc
        
        If ytdOut > 0 Or ytdProc > 0 Then
            n = n + 1
            outData(n, 1) = refinery
            outData(n, 2) = monthOut
            If lastYearOut > 0 Then outData(n, 3) = monthOut / lastYearOut - 1
            outData(n, 4) = monthProc
            outData(n, 5) = ytdOut
            outData(n, 6) = ytdProc
            If ytdProc > 0 Then
                ratio = ytdOut / ytdProc
                If ratio >= MIN_YIELD And ratio <= MAX_YIELD Then
                    outData(n, 7) = ratio
                    totBandOut = totBandOut + ytdOut
                    totBandProc = totBandProc + ytdProc
                End If
            End If
        End If
    Next refinery
    
    If totMonthOut = 0 Then
        Err.Raise vbObjectError + 1009, "BuildReport", "No output in the history for " & repYear & "-" & Format(repMonth, "00")
    End If
    
    Set ws = ThisWorkbook.Worksheets("Report")
    ws.Cells.ClearContents
    ws.Range("B2").Value = "Monthly refinery report"
    ws.Range("B3").Value = "Reference month: " & repYear & "-" & Format(repMonth, "00")
    ws.Range("B6").Resize(1, 7).Value = Array("Refinery", "Output (m3)", "Change vs last year", _
            "Processed (m3)", "Output YTD (m3)", "Processed YTD (m3)", "Yield YTD")
    ws.Range("B7").Resize(n, 7).Value = outData
    ws.Range("B7").Resize(n, 7).Sort Key1:=ws.Range("C7"), Order1:=xlDescending, header:=xlNo
    
    ' Total line, written after the sort
    ws.Cells(7 + n, 2).Value = "Total"
    ws.Cells(7 + n, 3).Value = totMonthOut
    If totLastYear > 0 Then ws.Cells(7 + n, 4).Value = totMonthOut / totLastYear - 1
    ws.Cells(7 + n, 5).Value = totMonthProc
    ws.Cells(7 + n, 6).Value = totYtdOut
    ws.Cells(7 + n, 7).Value = totYtdProc
    If totBandProc > 0 Then ws.Cells(7 + n, 8).Value = totBandOut / totBandProc
    
    MsgBox "Report built: " & n & " refineries.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Report failed: " & Err.Description, vbCritical
End Sub
