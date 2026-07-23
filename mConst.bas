Attribute VB_Name = "mConst"
'Const System

'Const APPNAME = "Onyx"
'Const MAXFILES = 32

'6/3/2026
Type ConstInfo
    Name As String
    Value As String
    ValueType As Integer   '0=Integer 1=String
End Type

Global Consts(500) As ConstInfo
Global ConstCount As Integer

Dim ErrorSTRING As String

'6/3/2026
Function FindConst(ByVal constName As String) As Integer

    Dim I As Integer

    For I = 0 To ConstCount - 1

        If UCase$(Consts(I).Name) = UCase$(constName) Then

            FindConst = I
            Exit Function

        End If

    Next I

    FindConst = -1

End Function

'6/3/2026
Sub AddConst(ByVal constName As String, _
             ByVal constValue As String, _
             ByVal constType As Integer)

    Dim idx As Integer

    idx = FindConst(constName)

    If idx >= 0 Then

        ErrorSTRING = "DUPLICATE CONST: " & constName
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub

    End If

    idx = ConstCount

    Consts(idx).Name = constName
    Consts(idx).Value = constValue
    Consts(idx).ValueType = constType

    ConstCount = ConstCount + 1

End Sub

'6/3/2026
'Syntax: CONST APPNAME = "Onyx"
'Syntax: Const MAXFILES = 32
Sub ParseConstDefinition()

    Dim constName As String
    Dim constValue As String
    Dim constType As Integer

    constName = TOK

    Call GETSYM

    Call EXPECT("=")

    If TOKTYPE = TOK_STRING Then

        constValue = TOK
        constType = 1

    Else

        constValue = TOK
        constType = 0

    End If

    Call AddConst(constName, constValue, constType)

End Sub




