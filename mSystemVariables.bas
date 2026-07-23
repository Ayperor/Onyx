Attribute VB_Name = "SystemVariables"
Type SysVarInfo
    Name As String
    Value As String
End Type

Global SYSVARS(100) As SysVarInfo
Global SYSVARCOUNT As Integer

Sub SYSVARSSTMT()

    Dim I As Integer
    PRINTNL "System Variables:"
    For I = LBound(SYSVARS) To UBound(SYSVARS)
        If SYSVARS(I).Name <> "" Then
            PRINTL vbTab '& ";"
            PRINTL SYSVARS(I).Name & vbTab '& ";"
            PRINTNL SYSVARS(I).Value
        End If
    Next I
    PRINTNL "Syntax: A = SysVars(" & Chr(34) & "VARNAME" & Chr(34) & ")"
    
End Sub

Function GetSysVarByName(ByVal VarName As String) As String

    Dim I As Integer

    For I = 0 To SYSVARCOUNT - 1

        If UCase$(SYSVARS(I).Name) = UCase$(VarName) Then

            GetSysVarByName = SYSVARS(I).Value
            Exit Function

        End If

    Next I

    GetSysVarByName = ""

End Function

Sub AddToSysVars(ByVal Name As String, ByVal Value As String)

    Dim I As Integer

    ' ----------------------------------------
    ' Search for existing entry (UPDATE PATH)
    ' ----------------------------------------
    For I = 0 To SYSVARCOUNT - 1

        If UCase$(SYSVARS(I).Name) = UCase$(Name) Then

            SYSVARS(I).Value = Value
            Exit Sub

        End If

    Next I

    ' ----------------------------------------
    ' NOT FOUND ? ADD NEW ENTRY
    ' ----------------------------------------
    SYSVARS(SYSVARCOUNT).Name = Name
    SYSVARS(SYSVARCOUNT).Value = Value

    SYSVARCOUNT = SYSVARCOUNT + 1

End Sub
