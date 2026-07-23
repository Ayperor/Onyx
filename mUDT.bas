Attribute VB_Name = "mUDT"
'Extends Variable system into UDTs
Option Explicit

'6/3/2026 - There are hooks in other parts of the application (DIMSTMT)
'but the majority of the UDT code is here.

Public Type UDTField
    Name As String
    varType As Integer
    isArray As Boolean
    arraySize As Integer
End Type

Public Type UDTDefinition
    Name As String
    FieldCount As Integer
    Fields(100) As UDTField
End Type

Public UDTs(100) As UDTDefinition

Public UDTCount As Integer

Public Type UDTValue

    IntValue As Integer
    StrValue As String

End Type

Public Type UDTInstance

    Name As String

    typeIndex As Integer

    Values(100) As UDTValue

End Type

Public UDTVars(100) As UDTInstance

Public UDTVarCount As Integer

Private ErrorSTRING As String

'Call this anywhere you call:
'CLEARVariables
'CLEARFUNCTIONS
Public Sub CLEARUDTS()

    UDTCount = 0

End Sub

Public Function FindUDT(ByVal TypeName As String) As Integer

    Dim I As Integer

    For I = 0 To UDTCount - 1

        If UCase$(UDTs(I).Name) = UCase$(TypeName) Then

            FindUDT = I

            Exit Function

        End If

    Next I

    FindUDT = -1

End Function

Private Sub ParseUDTField(ByVal UDTIndex As Integer)

    Dim fld As Integer

    fld = UDTs(UDTIndex).FieldCount

    UDTs(UDTIndex).Fields(fld).Name = TOK

    Call GETSYM

    Call EXPECT("AS")

    If ERRORS <> 0 Then Exit Sub

    If UCase$(TOK) = "INTEGER" Then

        UDTs(UDTIndex).Fields(fld).varType = 0

    ElseIf UCase$(TOK) = "STRING" Then

        UDTs(UDTIndex).Fields(fld).varType = 1

    Else

        ErrorSTRING = "PARSEUDTFIELD():UNKNOWN FIELD TYPE"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1

        Exit Sub

    End If

    UDTs(UDTIndex).FieldCount = _
        UDTs(UDTIndex).FieldCount + 1

    Call SkipToEOL

End Sub

Public Sub TYPESTMT()

    Dim UDTIndex As Integer

    If TOKTYPE <> TOK_IDENT Then
        ErrorSTRING = "TYPESTMT():EXPECTED TYPE NAME"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    UDTIndex = UDTCount
    UDTCount = UDTCount + 1

    UDTs(UDTIndex).Name = TOK
    UDTs(UDTIndex).FieldCount = 0

    Call SkipToEOL

    Do While CURLINE <= (MAX_LINES - 1)

        If TOK = "" Then
            Call INITGETSYM(CURLINE + 1)
        Else

            If MATCH("END") Then
                If MATCH("TYPE") Then
                    Exit Do
                End If
            End If

            ' key idea: delegate parsing
            Call UDT_FIELD_STMT(UDTIndex)

            If ERRORS <> 0 Then Exit Sub

            Call SkipToEOL

        End If

    Loop

End Sub

Public Sub UDT_FIELD_STMT(ByVal UDTIndex As Integer)

    Dim fieldName As String
    Dim FieldType As Integer
    Dim fieldIndex As Integer
    Dim isArray As Integer
    Dim arraySize As Integer

    ' -----------------------------
    ' Parse name
    ' -----------------------------
    fieldName = TOK
    Call GETSYM

    ' -----------------------------
    ' Optional array support (future proofing)
    ' -----------------------------
    If MATCH("(") Then
        isArray = 1
        arraySize = EXPRESSION()
        Call EXPECT(")")
    Else
        isArray = 0
        arraySize = 0
    End If

    ' -----------------------------
    ' Expect AS
    ' -----------------------------
    If MATCH("AS") = 0 Then
        ErrorSTRING = "UDT_FIELD_STMT():" + " EXPECTED 'AS' GOT " + TOK
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    ' -----------------------------
    ' Type resolution
    ' -----------------------------
    If UCase$(TOK) = "INTEGER" Then
        FieldType = 0
    ElseIf UCase$(TOK) = "STRING" Then
        FieldType = 1
    Else
        ErrorSTRING = "UDT_FIELD_STMT():EXPECTED INTEGER OR STRING"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    Call GETSYM

    ' -----------------------------
    ' Store in UDT definition
    ' -----------------------------
    fieldIndex = UDTs(UDTIndex).FieldCount

    UDTs(UDTIndex).Fields(fieldIndex).Name = fieldName
    UDTs(UDTIndex).Fields(fieldIndex).varType = FieldType
    UDTs(UDTIndex).Fields(fieldIndex).isArray = isArray
    UDTs(UDTIndex).Fields(fieldIndex).arraySize = arraySize

    UDTs(UDTIndex).FieldCount = fieldIndex + 1

End Sub

Public Function FindUDTVariable( _
    ByVal VarName As String) As Integer

    Dim I As Integer

    For I = 0 To UDTVarCount - 1

        If UCase$(UDTVars(I).Name) = UCase$(VarName) Then

            FindUDTVariable = I

            Exit Function

        End If

    Next I

    FindUDTVariable = -1

End Function

Public Sub DeclareUDTVariable( _
    ByVal VarName As String, _
    ByVal typeIndex As Integer)

    Dim n As Integer

    n = UDTVarCount

    UDTVarCount = UDTVarCount + 1

    UDTVars(n).Name = VarName

    UDTVars(n).typeIndex = typeIndex

End Sub

Public Function FindUDTField( _
    ByVal typeIndex As Integer, _
    ByVal fieldName As String) As Integer

    Dim I As Integer

    For I = 0 To UDTs(typeIndex).FieldCount - 1

        If UCase$(UDTs(typeIndex).Fields(I).Name) = _
           UCase$(fieldName) Then

            FindUDTField = I
            Exit Function

        End If

    Next I

    FindUDTField = -1

End Function

'6/4/2026
Public Function IsUDTMemberReference( _
    ByVal VarName As String) As Integer

    If FindUDTVariable(VarName) >= 0 Then

        If TOK = "." Then
            IsUDTMemberReference = True
            Exit Function
        End If

    End If

    IsUDTMemberReference = False

End Function
'6/4/2026
Public Sub PRINTUDTMember(ByVal VarName As String, _
                          Optional ByVal FileNum As Integer = -1)

    Dim udtVarIndex As Integer
    Dim fieldIndex As Integer
    Dim fieldName As String
    Dim typeIndex As Integer

    ' TOK should currently be "."
    Call GETSYM

    fieldName = TOK

    udtVarIndex = FindUDTVariable(VarName)

    typeIndex = UDTVars(udtVarIndex).typeIndex

    fieldIndex = FindUDTField(typeIndex, fieldName)

    If fieldIndex < 0 Then

        ErrorSTRING = "PRINTUDTMEMBER():UNKNOWN FIELD " & fieldName
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1

        Exit Sub

    End If

    Call GETSYM

    If UDTs(typeIndex).Fields(fieldIndex).varType = 1 Then

        If FileNum >= 0 Then
            Print #FileNum, _
                UDTVars(udtVarIndex).Values(fieldIndex).StrValue
        Else
            PRINTL UDTVars(udtVarIndex).Values(fieldIndex).StrValue '& ";"
        End If

    Else

        If FileNum >= 0 Then
            Print #FileNum, UDTVars(udtVarIndex).Values(fieldIndex).IntValue
        Else
            PRINTL CStr(UDTVars(udtVarIndex).Values(fieldIndex).IntValue) '& ";"
        End If

    End If

End Sub

