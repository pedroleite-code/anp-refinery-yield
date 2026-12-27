Attribute VB_Name = "modReport"
Option Explicit

Private Const MIN_YIELD As Double = 0.75
Private Const MAX_YIELD As Double = 1.25
Private Const COL_REFINERY As Long = 4
Private Const COL_PRODUCT As Long = 5
Private Const BY_REFINERY As String = "*"


Private Sub SumHistory(ByVal historyFile As String, ByVal prefix As String, ByVal groupCol As Long, _
        ByVal names As Object, ByVal repYear As Long, ByVal repMonth As Long, ByVal totals As Object)
    Dim lines() As String, fields() As String
    Dim groupName As String
    Dim rowYear As Long, rowMonth As Long, i As Long
    Dim volume As Double
    Dim rowPrefix As String

    lines = Split(ReadUtf8File(GetProjectRoot() & "\data\processed\" & historyFile), vbCrLf)
    For i = 1 To UBound(lines)
        If Len(lines(i)) > 0 Then
            fields = Split(lines(i), ";")
            rowYear = CLng(fields(0))
            rowMonth = CLng(fields(2))
            If groupCol = COL_REFINERY Then groupName = names(fields(4)) Else groupName = fields(groupCol)
            volume = Val(fields(6))
            rowPrefix = prefix
            If prefix = BY_REFINERY Then rowPrefix = names(fields(4))

            If rowYear = repYear And rowMonth = repMonth Then
                totals(rowPrefix & "|MONTH|" & groupName) = totals(rowPrefix & "|MONTH|" & groupName) + volume
            End If
            If rowYear = repYear And rowMonth <= repMonth Then
                totals(rowPrefix & "|YTD|" & groupName) = totals(rowPrefix & "|YTD|" & groupName) + volume
            End If
            If rowYear = repYear - 1 And rowMonth = repMonth Then
                totals(rowPrefix & "|LASTYEAR|" & groupName) = totals(rowPrefix & "|LASTYEAR|" & groupName) + volume
            End If
        End If
    Next i
End Sub
Private Function WriteMix(ByVal ws As Worksheet, ByVal mixRow As Long, ByVal totals As Object, _
        ByVal prefix As String, ByVal mixTitle As String, _
        ByVal totMonthOut As Double, ByVal totLastYear As Double, ByVal totYtdOut As Double) As Long
    Dim k As Variant
    Dim product As String, ytdPrefix As String
    Dim mixData() As Variant
    Dim m As Long, totalRow As Long
    Dim monthOut As Double, lastYearOut As Double, ytdOut As Double
    Dim sumMonth As Double, sumLastYear As Double, sumYtd As Double

    ytdPrefix = prefix & "|YTD|"
    ReDim mixData(1 To totals.Count, 1 To 7)
    For Each k In totals.keys
        If Left(k, Len(ytdPrefix)) = ytdPrefix Then
            product = Mid(k, Len(ytdPrefix) + 1)
            monthOut = totals(prefix & "|MONTH|" & product)
            lastYearOut = totals(prefix & "|LASTYEAR|" & product)
            ytdOut = totals(k)
            If ytdOut > 0 Or lastYearOut > 0 Then
                m = m + 1
                mixData(m, 1) = product
                mixData(m, 2) = monthOut
                If totMonthOut > 0 Then mixData(m, 3) = monthOut / totMonthOut
                If totLastYear > 0 Then
                    mixData(m, 4) = lastYearOut / totLastYear
                    If totMonthOut > 0 Then mixData(m, 5) = (mixData(m, 3) - mixData(m, 4)) * 100
                End If
                mixData(m, 6) = ytdOut
                mixData(m, 7) = ytdOut / totYtdOut
                sumMonth = sumMonth + monthOut
                sumLastYear = sumLastYear + lastYearOut
                sumYtd = sumYtd + ytdOut
            End If
        End If
    Next k

    ws.Cells(mixRow - 1, 2).Value = mixTitle
    ws.Cells(mixRow, 2).Resize(1, 7).Value = Array("Product", "Output (m3)", "Share", _
        "Share last year", "Change (pp)", "Output YTD (m3)", "Share YTD")
    ws.Cells(mixRow + 1, 2).Resize(m, 7).Value = mixData
    ws.Cells(mixRow + 1, 2).Resize(m, 7).Sort Key1:=ws.Cells(mixRow + 1, 3), Order1:=xlDescending, header:=xlNo

    ' Totals come from the products, so they check the refinery table
    totalRow = mixRow + m + 1
    ws.Cells(totalRow, 2).Value = "Total"
    ws.Cells(totalRow, 3).Value = sumMonth
    If totMonthOut > 0 Then ws.Cells(totalRow, 4).Value = sumMonth / totMonthOut
    If totLastYear > 0 Then ws.Cells(totalRow, 5).Value = sumLastYear / totLastYear
    ws.Cells(totalRow, 7).Value = sumYtd
    ws.Cells(totalRow, 8).Value = sumYtd / totYtdOut

    WriteMix = totalRow
End Function
 Private Sub WriteNotes(ByVal ws As Worksheet, ByVal firstRow As Long)
    ws.Cells(firstRow, 2).Value = "Yield YTD: output / processed volume, from January to the reference month. Blank when outside 0.75 to 1.25."
    ws.Cells(firstRow + 1, 2).Value = "Total yield uses only the refineries inside that range, so it is not the ratio of the two YTD totals."
    ws.Cells(firstRow + 2, 2).Value = "Changes compare with the same month of the previous year; pp = percentage points."
    ws.Cells(firstRow + 3, 2).Value = "Source: ANP open data (CC BY), aggregated by this project. Not affiliated with or endorsed by the ANP."
    ws.Cells(firstRow, 2).Resize(4, 1).Font.Size = 8
 End Sub
 
 Private Sub FormatReport(ByVal ws As Worksheet, ByVal totalRow As Long, ByVal mixRow As Long, ByVal lastRow As Long)
    Dim r As Variant
    
    ws.Columns("B").ColumnWidth = 26
    ws.Columns("C:H").ColumnWidth = 13
    ws.Range("B2").Font.Size = 16
    ws.Range("B2").Font.Bold = True
    ws.Cells(mixRow - 1, 2).Font.Bold = True
    
    For Each r In Array(6, mixRow)
        With ws.Cells(r, 2).Resize(1, 7)
            .Font.Bold = True
            .Font.Color = vbWhite
            .Interior.Color = RGB(31, 56, 100)
            .WrapText = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
    Next r
    For Each r In Array(totalRow, lastRow)
        With ws.Cells(r, 2).Resize(1, 7)
            .Font.Bold = True
            .Borders(xlEdgeTop).LineStyle = xlContinuous
        End With
    Next r
    
    ws.Range("C7:G" & totalRow).NumberFormat = "#,##0"
    ws.Range("D7:D" & totalRow).NumberFormat = "+0.0%;-0.0%;0.0%"
    ws.Range("H7:H" & totalRow).NumberFormat = "0.000"
    ws.Range("C" & mixRow + 1 & ":G" & lastRow).NumberFormat = "#,##0"
    ws.Range("D" & mixRow + 1 & ":E" & lastRow).NumberFormat = "0.0%"
    ws.Range("F" & mixRow + 1 & ":F" & lastRow).NumberFormat = "+0.00;-0.00;0.00"
    ws.Range("H" & mixRow + 1 & ":H" & lastRow).NumberFormat = "0.0%"
    
    With ws.PageSetup
        .PrintArea = ws.Range("B2:H" & lastRow + 5).Address
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .CenterHorizontally = True
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With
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
    Dim mixRow As Long, lastRow As Long
    
    On Error GoTo ErrHandler
    repYear = CLng(ThisWorkbook.Worksheets("Panel").Range("C12").Value)
    repMonth = CLng(ThisWorkbook.Worksheets("Panel").Range("C13").Value)
    
    LoadRefineryLookup
    Set names = LoadRefineryNames()
    Set totals = CreateObject("Scripting.Dictionary")
    SumHistory PRODUCTION_HISTORY, "OUT", COL_REFINERY, names, repYear, repMonth, totals
    SumHistory PROCESSING_HISTORY, "PROC", COL_REFINERY, names, repYear, repMonth, totals
    SumHistory PRODUCTION_HISTORY, "MIX", COL_PRODUCT, names, repYear, repMonth, totals
    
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
    ws.Cells.Clear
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
    
    mixRow = 7 + n + 3
        lastRow = WriteMix(ws, mixRow, totals, "MIX", "Product mix, all refineries", totMonthOut, totLastYear, totYtdOut)
    WriteNotes ws, lastRow + 2
    FormatReport ws, 7 + n, mixRow, lastRow
    
    MsgBox "Report built: " & n & " refineries.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Report failed: " & Err.Description, vbCritical
End Sub

Private Sub EnsureFolder(ByVal folderPath As String)
    If Dir(folderPath, vbDirectory) = "" Then MkDir folderPath
End Sub

Private Sub SavePDF(ByVal ws As Worksheet, ByVal pdfPath As String, ByVal openFile As Boolean)
    Dim oldDecimal As String, oldThousands As String, errText As String
    Dim oldSystem As Boolean
    Dim errNumber As Long
    
    oldDecimal = Application.DecimalSeparator
    oldThousands = Application.ThousandsSeparator
    oldSystem = Application.UseSystemSeparators
    
    On Error GoTo CleanUp
    ' English number format in the PDF, whatever the computer settings
    Application.DecimalSeparator = "."
    Application.ThousandsSeparator = ","
    Application.UseSystemSeparators = False
    ws.ExportAsFixedFormat Type:=xlTypePDF, fileName:=pdfPath, IncludeDocProperties:=False, OpenAfterPublish:=openFile
    
CleanUp:
    errNumber = Err.Number
    errText = Err.Description
    On Error GoTo 0
    Application.DecimalSeparator = oldDecimal
    Application.ThousandsSeparator = oldThousands
    Application.UseSystemSeparators = oldSystem
    If errNumber <> 0 Then Err.Raise errNumber, "SavePDF", errText
End Sub

Public Sub ExportReportPdf()
    Dim ws As Worksheet
    Dim pdfPath As String

    On Error GoTo ErrHandler
    Set ws = ThisWorkbook.Worksheets("Report")
    If ws.Range("B3").Value = "" Then
        Err.Raise vbObjectError + 1010, "ExportReportPdf", "The Report sheet is empty. Build the report first."
    End If

    EnsureFolder GetProjectRoot() & "\reports"
    pdfPath = GetProjectRoot() & "\reports\refinery_report_" & Right(ws.Range("B3").Value, 7) & ".pdf"
    SavePDF ws, pdfPath, True
    MsgBox "PDF saved: " & pdfPath, vbInformation
    Exit Sub
ErrHandler:
    MsgBox "PDF export failed: " & Err.Description, vbCritical
End Sub

Public Sub ExportRefineryPdfs()
    Dim wsGen As Worksheet, ws As Worksheet
    Dim names As Object, totals As Object
    Dim data As Variant
    Dim refMonth As String, folderPath As String, refinery As String, resultText As String
    Dim repYear As Long, repMonth As Long
    Dim i As Long, c As Long, lastLine As Long, lastRow As Long, fileCount As Long
    
    On Error GoTo ErrHandler
    Set wsGen = ThisWorkbook.Worksheets("Report")
    Set ws = ThisWorkbook.Worksheets("RefineryReport")
    If wsGen.Range("B3").Value = "" Then
        Err.Raise vbObjectError + 1010, "ExportRefineryPdfs", "The Report sheet is empty. Build the report first."
    End If
    
    ' Month and refinery figures come from the general report
    refMonth = Right(wsGen.Range("B3").Value, 7)
    repYear = CLng(Left(refMonth, 4))
    repMonth = CLng(Right(refMonth, 2))
    data = wsGen.Range("B6").CurrentRegion.Value
    lastLine = UBound(data, 1)
    
    LoadRefineryLookup
    Set names = LoadRefineryNames()
    Set totals = CreateObject("Scripting.Dictionary")
    SumHistory PRODUCTION_HISTORY, "OUT", COL_REFINERY, names, repYear, repMonth, totals
    SumHistory PRODUCTION_HISTORY, BY_REFINERY, COL_PRODUCT, names, repYear, repMonth, totals
    
    EnsureFolder GetProjectRoot() & "\reports"
    folderPath = GetProjectRoot() & "\reports\" & refMonth
    EnsureFolder folderPath
    
    Application.ScreenUpdating = False
    For i = 2 To lastLine - 1
        If data(i, 5) > 0 Then
            refinery = data(i, 1)
            ws.Cells.Clear
            ws.Range("B2").Value = "Refinery report: " & refinery
            ws.Range("B3").Value = "Reference month: " & refMonth
            For c = 1 To 7
                ws.Cells(6, c + 1).Value = data(1, c)
                ws.Cells(7, c + 1).Value = data(i, c)
                ws.Cells(8, c + 1).Value = data(lastLine, c)
            Next c
            ws.Range("B8").Value = "All refineries"
            
            lastRow = WriteMix(ws, 11, totals, refinery, "Product mix, " & refinery, _
                    data(i, 2), totals("OUT|LASTYEAR|" & refinery), data(i, 5))
            WriteNotes ws, lastRow + 2
            FormatReport ws, 8, 11, lastRow
            SavePDF ws, folderPath & "\" & Replace(refinery, " ", "_") & ".pdf", False
            fileCount = fileCount + 1
        End If
    Next i
    resultText = fileCount & " PDFs saved in " & folderPath

CleanUp:
    Application.ScreenUpdating = True
    MsgBox resultText
    Exit Sub
ErrHandler:
    resultText = "Refinery PDFs failed after " & fileCount & " files: " & Err.Description
    Resume CleanUp
End Sub
