Attribute VB_Name = "mRuntime"
'5/22/2026
' =========================================================
' FILE SYSTEM
' =========================================================

Type FileHandle
    InUse As Integer
    FileNum As Integer
    FilePath As String
    Mode As String
End Type

Global FILES(1 To 16) As FileHandle

'5/31/2026
Global IFSTACK(100) As Integer
Global IFSP As Integer

'5/13/2026 - Adding FOR/Next... stack
Global FORSTACK(100) As Integer
Global FORVAR(100) As String
Global FORLIMIT(100) As Integer
Global FORSP As Integer
Global FORSTEP(100) As Integer
Global FORDEPTH As Integer
'
'gosub/return stack
Global GOSUBSTACK(100) As Integer
Global GOSUBSP As Integer

'File system helpers
'5/22/2026
' =========================================================
' INIT FILE SYSTEM
' =========================================================
Sub InitFileSystem()

    Dim i As Integer

    For i = 1 To 16

        FILES(i).InUse = 0
        FILES(i).FileNum = i
        FILES(i).FilePath = ""
        FILES(i).Mode = ""

    Next i

End Sub

'5/22/2026
Function BASIC_EOF(ByVal n As Integer) As Integer

    If IsFileOpen(n) = 0 Then
        BASIC_EOF = -1
        Exit Function
    End If

    BASIC_EOF = EOF(n)

End Function

Function IsFileOpen(ByVal n As Integer) As Integer

    If n < 1 Or n > 16 Then
        IsFileOpen = 0
        Exit Function
    End If

    IsFileOpen = FILES(n).InUse

End Function

