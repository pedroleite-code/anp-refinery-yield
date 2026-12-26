Attribute VB_Name = "modFileIO"
Option Explicit

Public Function GetProjectRoot() As String
    GetProjectRoot = Left(ThisWorkbook.Path, InStrRev(ThisWorkbook.Path, "\") - 1)
End Function

Public Function ReadUtf8File(ByVal filePath As String) As String
    Dim stream As Object
    
    If Dir(filePath) = "" Then
        Err.Raise vbObjectError + 1001, "ReadUtf8File", "File not found: " & filePath
    End If
    
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2           ' text
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    ReadUtf8File = stream.ReadText
    stream.Close
End Function

Public Sub WriteUtf8File(ByVal filePath As String, ByVal content As String)
    Dim stream As Object
    
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2             ' text
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText content
    stream.SaveToFile filePath, 2
    stream.Close
End Sub

Public Sub AppendUtf8File(ByVal filePath As String, ByVal header As String, ByVal newText As String)
    Dim content As String
    
    If Dir(filePath) = "" Then
        content = header & vbCrLf
    Else
        content = ReadUtf8File(filePath)
    End If
    WriteUtf8File filePath, content & newText
End Sub



