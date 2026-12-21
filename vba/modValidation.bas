Attribute VB_Name = "modValidation"
Option Explicit

Private Function LoadRefineryNames() As Object
    Dim names As Object
    Dim ws As Worksheet
    Dim data As Variant
    Dim r As Long
    
    Set ws = ThisWorkbook.Worksheets("RefineryLookup")
    If ws.Range("A2").Value = "" Then
        Err.Raise vbObjectError + 1005, "LoadRefineryNames", "RefineryLookup is empty. Run LoadRefineryLookup first."
    End If
    
    Set names = CreateObject("Scripting.Dictionary")
    data = ws.Range("A1").CurrentRegion.Value
    
    For r = 2 To UBound(data, 1)
        If Not names.Exists(data(r, 1)) Then
            names.Add data(r, 1), data(r, 3)
        End If
    Next r
    
    Set LoadRefineryNames = names
End Function

Private Function ValidateStaging(ByVal sheetName As String) As Long
    Dim refineries As Object
    Dim keys As Object
    Dim ws As Worksheet
    Dim data As Variant
    Dim r As Long
    Dim rowKey As String
    
    Set ws = ThisWorkbook.Worksheets(sheetName)
    If ws.Range("A2").Value = "" Then
        Err.Raise vbObjectError + 1006, "ValidateStaging", sheetName & " is empty. Run the staging load first."
    End If
    
    Set refineries = LoadRefineryNames()
    Set keys = CreateObject("Scripting.Dictionary")
    data = ws.Range("A1").CurrentRegion.Value
    
    For r = 2 To UBound(data, 1)
        If Not refineries.Exists(data(r, 5)) Then
            Err.Raise vbObjectError + 1004, "ValidateStaging", "Unknown refinery '" & data(r, 5) & "' in row " & r & " of " & sheetName
        End If
        
        rowKey = data(r, 1) & "|" & data(r, 3) & "|" & data(r, 5) & "|" & data(r, 6)
        If keys.Exists(rowKey) Then
            Err.Raise vbObjectError + 1003, "ValidateStaging", "Duplicate key " & rowKey & " in rows " & keys(rowKey) & " and " & r & " of " & sheetName
        End If
        keys.Add rowKey, r
    Next r
    
    ValidateStaging = UBound(data, 1) - 1
    
End Function

Public Sub ValidateProductionStaging()
    Dim rowCount As Long
    On Error GoTo ErrHandler
    rowCount = ValidateStaging("StgProduction")
    MsgBox "Production staging valid: " & rowCount & " rows checked.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Production validation failed: " & Err.Description, vbCritical
End Sub

Public Sub ValidateProcessingStaging()
    Dim rowCount As Long
    On Error GoTo ErrHandler
    rowCount = ValidateStaging("StgProcessing")
    MsgBox "Processing staging valid: " & rowCount & " rows checked.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Processing validation failed: " & Err.Description, vbCritical
End Sub
    
