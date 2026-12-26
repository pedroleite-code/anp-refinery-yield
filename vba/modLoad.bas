Attribute VB_Name = "modLoad"
Option Explicit

Public Const RUN_LOG As String = "load_log.csv"
Private Const CHANGE_LOG As String = "change_log.csv"
Private Const RUN_HEADER As String = "timestamp;dataset;source_file;rows_staged;inserted;updated;removed;unchanged;status;message"
Private Const CHANGE_HEADER As String = "timestamp;dataset;key;change_type;old_value;new_value"
Private Const MAX_REMOVED_SHARE As Double = 0.005

Private Sub WriteChangeLog(ByVal filePath As String, ByVal stamp As String, _
        ByVal dataset As String, ByVal changes As Collection)
    Dim changeLines() As String
    Dim i As Long
    
    If changes.Count = 0 Then Exit Sub
    
    ReDim changeLines(1 To changes.Count)
    For i = 1 To changes.Count
        changeLines(i) = stamp & ";" & dataset & ";" & changes(i)
    Next i
    AppendUtf8File filePath, CHANGE_HEADER, Join(changeLines, vbCrLf) & vbCrLf
End Sub

Private Sub RunLoad(ByVal dataset As String, ByVal sheetName As String, _
        ByVal historyFile As String, ByVal headerStart As String)
    Dim filePath As Variant
    Dim folderPath As String, sourceFile As String, stamp As String
    Dim status As String, message As String
    Dim changes As Collection
    Dim nStaged As Long
    Dim nInserted As Long, nUpdated As Long, nRemoved As Long, nUnchanged As Long
    
    filePath = Application.GetOpenFilename("CSV files(*.csv), *.csv", , "Select the ANP " & dataset & " file")
    If filePath = False Then Exit Sub
    
    status = "FAILED"
    On Error GoTo ErrHandler
    
    stamp = Format(Now, "yyyy-mm-dd hh:nn:ss")
    sourceFile = Dir(CStr(filePath))
    folderPath = GetProjectRoot() & "\data\processed"
    If Dir(folderPath, vbDirectory) = "" Then MkDir folderPath
    
    ' Stop now if the run log cannot be written
    AppendUtf8File folderPath & "\" & RUN_LOG, RUN_HEADER, ""
    
    LoadRefineryLookup
    StageAnpFile CStr(filePath), sheetName
    
    ' The two ANP files share the same layout: check the volume column name
    If Left(ThisWorkbook.Worksheets(sheetName).Range("G1").Value, 5) <> headerStart Then
        Err.Raise vbObjectError + 1007, "RunLoad", "Not a " & dataset & " file: " & sourceFile
    End If
    
    nStaged = ValidateStaging(sheetName)
    
    Set changes = New Collection
    CompareWithHistory sheetName, historyFile, nInserted, nUpdated, nRemoved, nUnchanged, changes
    
    If nRemoved > MAX_REMOVED_SHARE * (nUpdated + nRemoved + nUnchanged) Then
        Err.Raise vbObjectError + 1008, "RunLoad", "Too many removed keys (" & nRemoved & "). Incomplete or outdated file?"
    End If
    
    ' Change log first: if saving the history fails, the next run finds the same changes
    WriteChangeLog folderPath & "\" & CHANGE_LOG, stamp, dataset, changes
    SaveHistory sheetName, historyFile
    status = "SUCCESS"
    
WriteLog:
    On Error GoTo LogError
    AppendUtf8File folderPath & "\" & RUN_LOG, RUN_HEADER, _
        Join(Array(stamp, dataset, sourceFile, nStaged, nInserted, nUpdated, nRemoved, nUnchanged, status, message), ";") & vbCrLf
    
    If status = "SUCCESS" Then
        MsgBox "Load finished: " & dataset & vbCrLf & "Inserted: " & nInserted & vbCrLf & _
            "Updated: " & nUpdated & vbCrLf & "Removed: " & nRemoved & vbCrLf & _
            "Unchanged: " & nUnchanged, vbInformation
    Else
        MsgBox "Load failed: " & message & vbCrLf & "The history was not changed.", vbCritical
    End If
    Exit Sub

ErrHandler:
    message = Replace(Replace(Err.Description, ";", ","), vbCrLf, " ")
    Resume WriteLog
    
LogError:
    MsgBox "Load status: " & status & ". The run log could not be written: " & Err.Description & vbCrLf & message, vbCritical
End Sub

Public Sub RunProductionLoad()
    RunLoad "production", "StgProduction", PRODUCTION_HISTORY, "PRODU"
    RefreshPanel
End Sub
Public Sub RunProcessingLoad()
    RunLoad "processing", "StgProcessing", PROCESSING_HISTORY, "PROCE"
    RefreshPanel
End Sub
