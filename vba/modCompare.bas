Attribute VB_Name = "modCompare"
Option Explicit

Private Const TOLERANCE As Double = 0.000001

Public Sub CompareWithHistory(ByVal sheetName As String, ByVal historyFile As String, _
        ByRef nInserted As Long, ByRef nUpdated As Long, ByRef nRemoved As Long, _
        ByRef nUnchanged As Long, ByVal changes As Collection)
    Dim ws As Worksheet
    Dim history As Object
    Dim data As Variant
    Dim lines() As String
    Dim fields() As String
    Dim historyPath As String
    Dim rowKey As String
    Dim newValue As Double, oldValue As Double
    Dim i As Long, r As Long
    Dim k As Variant
    
    nInserted = 0: nUpdated = 0: nRemoved = 0: nUnchanged = 0
    
    Set ws = ThisWorkbook.Worksheets(sheetName)
    If ws.Range("A2").Value = "" Then
        Err.Raise vbObjectError + 1006, "CompareWithHistory", sheetName & " is empty. Run the staging load first."
    End If
    data = ws.Range("A1").CurrentRegion.Value
    
    ' First load: no history file, every row is inserted (D6)
    historyPath = GetProjectRoot() & "\data\processed\" & historyFile
    If Dir(historyPath) = "" Then
        nInserted = UBound(data, 1) - 1
        Exit Sub
    End If
    
    ' History file into a dictionary: key -> volume
    Set history = CreateObject("Scripting.Dictionary")
    lines = Split(ReadUtf8File(historyPath), vbCrLf)
    For i = 1 To UBound(lines)
        If Len(lines(i)) > 0 Then
            fields = Split(lines(i), ";")
            history.Add fields(0) & "|" & fields(2) & "|" & fields(4) & "|" & fields(5), Val(fields(6))
        End If
    Next i
    
    ' Classify every staging row
    For r = 2 To UBound(data, 1)
        rowKey = data(r, 1) & "|" & data(r, 3) & "|" & data(r, 5) & "|" & data(r, 6)
        newValue = data(r, 7)
        If Not history.Exists(rowKey) Then
            nInserted = nInserted + 1
            changes.Add rowKey & ";INSERTED;;" & FormatVolume(newValue)
        Else
            oldValue = history(rowKey)
            If Abs(newValue - oldValue) > TOLERANCE Then
                nUpdated = nUpdated + 1
                changes.Add rowKey & ";UPDATED;" & FormatVolume(oldValue) & ";" & FormatVolume(newValue)
            Else
                nUnchanged = nUnchanged + 1
            End If
            history.Remove rowKey
        End If
    Next r
    
    ' Keys left in the dictionary were not in the staging: removed
    For Each k In history.keys
        nRemoved = nRemoved + 1
        changes.Add k & ";REMOVED;" & FormatVolume(history(k)) & ";"
    Next k
End Sub

Public Sub TestCompareProduction()
    Dim changes As Collection
    Dim nInserted As Long, nUpdated As Long, nRemoved As Long, nUnchanged As Long
    Dim item As Variant
    Dim shown As Long
    
    On Error GoTo ErrHandler
    Set changes = New Collection
    CompareWithHistory "StgProduction", "history_production.csv", nInserted, nUpdated, nRemoved, nUnchanged, changes
    
    Debug.Print "--- " & Now & " ---"
    For Each item In changes
        Debug.Print item
        shown = shown + 1
        If shown = 10 Then Exit For
    Next item
    
    MsgBox "Inserted: " & nInserted & vbCrLf & "Updated: " & nUpdated & vbCrLf & _
           "Removed: " & nRemoved & vbCrLf & "Unchanged: " & nUnchanged, vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Comparison failed: " & Err.Description, vbCritical
End Sub



