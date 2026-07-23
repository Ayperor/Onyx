Attribute VB_Name = "mVariables"
Option Explicit
' ------------------------------------------------------------
' New Variable System for Named Variables
' ------------------------------------------------------------
Public Type Variable
    Name As String
    varType As Integer  ' 0 = integer, 1 = string
    IntValue As Integer
    StrValue As String
    IsDeclared As Boolean
    isArray As Integer '5/13/2026 - Added below for array support
    arraySize As Integer
    IntArray() As Integer
    StrArray() As String
End Type

' Variable table to store named variables
Public Variables(100) As Variable
Public VarCount As Integer

'5/22/2026 - Placeholder used for creating LOCAL variables
Global InFunctionScope As Integer

Dim ErrorSTRING As String
' ------------------------------------------------------------
' Initialize the new variable system
' ------------------------------------------------------------
Sub InitVariableSystem()
    LastFunction = ThisFunction
    ThisFunction = "InitVariableSystem"
    
    ' Initialize variable count
    VarCount = 0

    ' Clear the variable table
    Dim I As Integer
    For I = 0 To 100
        Variables(I).Name = ""
        Variables(I).varType = 0
        Variables(I).IntValue = 0
        Variables(I).StrValue = ""
        Variables(I).IsDeclared = False
    Next I
End Sub

'5/16/2026 reflects variables we have now, removed legacy system.
Public Sub CLEARVariables()
    LastFunction = ThisFunction
    ThisFunction = "CLEARVariables"
    
    Dim I As Integer

    ' ------------------------------------------------------------
    ' Clear global variables
    ' ------------------------------------------------------------
    For I = 0 To 100

        Variables(I).Name = ""
        Variables(I).varType = 0
        Variables(I).IntValue = 0
        Variables(I).StrValue = ""
        Variables(I).IsDeclared = False

        Variables(I).isArray = 0
        Variables(I).arraySize = 0

        Erase Variables(I).IntArray
        Erase Variables(I).StrArray

    Next I

    VarCount = 0

End Sub

'5/18/2026 newer
Sub IDSTMT()
    LastFunction = ThisFunction
    ThisFunction = "IDSTMT"
    
    Dim VarName As String
    Dim varIndex As Integer
    Dim localIndex As Integer

    Dim isArrayAccess As Integer
    Dim arrayIndex As Integer

    VarName = TOK

    Call GETSYM

    ' -------------------------------------------------
    ' UDT assignment '6/4/2026
    ' -------------------------------------------------
    Dim udtVarIndex As Integer
    Dim fieldIndex As Integer
    Dim fieldName As String
    
    udtVarIndex = FindUDTVariable(VarName)
    
    If udtVarIndex >= 0 Then
    
        If TOK <> "." Then
    
            ErrorSTRING = "IDSTMT():EXPECTED '.' AFTER UDT VARIABLE"
            ERRORS = 1
            Report ErrorSTRING, ThisFunction, LastFunction
            Exit Sub
    
        End If
    
        Call GETSYM
    
        fieldName = TOK
    
        fieldIndex = FindUDTField( _
            UDTVars(udtVarIndex).typeIndex, _
            fieldName)
    
        If fieldIndex < 0 Then
    
            ErrorSTRING = "IDSTMT():UNKNOWN FIELD " & fieldName
            Report ErrorSTRING, ThisFunction, LastFunction
            ERRORS = 1
    
            Exit Sub
    
        End If
    
        Call GETSYM
    
        Call EXPECT("=")
    
        If ERRORS <> 0 Then Exit Sub
    
        If UDTs(UDTVars(udtVarIndex).typeIndex) _
            .Fields(fieldIndex).varType = 1 Then
    
            UDTVars(udtVarIndex).Values(fieldIndex).StrValue = STRINGEXPR()
    
        Else
    
            UDTVars(udtVarIndex).Values(fieldIndex).IntValue = EXPRESSION()
    
        End If
    
        Exit Sub
    
    End If
    '
    ' -------------------------------------------------
    ' Array assignment
    ' -------------------------------------------------
    If TOK = "(" Then

        isArrayAccess = 1

        Call GETSYM

        arrayIndex = EXPRESSION()

        Call EXPECT(")")

    Else

        isArrayAccess = 0

    End If

    Call EXPECT("=")

'--------------------[Isolated: Allows Function name to accept a value]--------------------
    ' =========================================================
    ' FUNCTION NAME GUARD
    '
    ' Allow assignment to the active function's
    ' return variable inside that function.
    '
    ' Example:
    ' DEF FN LEFT(...) AS STRING
    ' LEFT = MID(...)
    ' =========================================================
    Dim fnIndex As Integer
    
    fnIndex = FindFunction(VarName)
    
    If fnIndex >= 0 Then
    
        If FUNCSP > 0 Then
    
            If CurrentFunction = fnIndex Then
    
                ' allowed:
                ' assigning to active function return variable
    
            Else
    
                ErrorSTRING = "IDSTMT():CANNOT ASSIGN TO FUNCTION NAME: " & VarName
                Report ErrorSTRING, ThisFunction, LastFunction
                ERRORS = 1
                Exit Sub
    
            End If
    
        Else
    
            ErrorSTRING = "IDSTMT():CANNOT ASSIGN TO FUNCTION NAME: " & VarName
            Report ErrorSTRING, ThisFunction, LastFunction
            ERRORS = 1
            Exit Sub
    
        End If
    
    End If
'------------------------------------------------------------------------------------------

    '6/3/2026 - Block Assignment to CONSTants
'    If FindConst(VarName) >= 0 Then
    
'        ErrorSTRING= "IDSTMT():CANNOT ASSIGN TO CONST"
'        report ErrorString,thisfunction,lastfunction
'        ERRORS = 1
    
'        Exit Sub
    
'    End If

    ' =================================================
    ' FUNCTION LOCAL VARIABLE
    ' =================================================
    If FUNCSP > 0 Then

        localIndex = FindLocalVariable(CurrentFunction, VarName)

        If localIndex >= 0 Then

            ' -------------------------------------------------
            ' ARRAY VARIABLE (LOCAL)
            ' -------------------------------------------------
            If FUNCSTACK(FUNCSP).Locals(localIndex).isArray Then

                If isArrayAccess = 0 Then
                    ErrorSTRING = "IDSTMT():ARRAY INDEX EXPECTED"
                    Report ErrorSTRING, ThisFunction, LastFunction
                    ERRORS = 1
                    Exit Sub
                End If

                If arrayIndex < 0 Or arrayIndex > FUNCSTACK(FUNCSP).Locals(localIndex).arraySize Then
                    ErrorSTRING = "IDSTMT():ARRAY INDEX OUT OF RANGE"
                    Report ErrorSTRING, ThisFunction, LastFunction
                    ERRORS = 1
                    Exit Sub
                End If

                If FUNCSTACK(FUNCSP).Locals(localIndex).varType = 1 Then
                    FUNCSTACK(FUNCSP).Locals(localIndex).StrArray(arrayIndex) = STRINGEXPR()
                    Exit Sub
                End If

                FUNCSTACK(FUNCSP).Locals(localIndex).IntArray(arrayIndex) = EXPRESSION()
                Exit Sub

            End If

            ' -------------------------------------------------
            ' NON-ARRAY LOCAL VARIABLE
            ' -------------------------------------------------
            If isArrayAccess <> 0 Then
                ErrorSTRING = "IDSTMT():VARIABLE IS NOT AN ARRAY"
                Report ErrorSTRING, ThisFunction, LastFunction
                ERRORS = 1
                Exit Sub
            End If

            If FUNCSTACK(FUNCSP).Locals(localIndex).varType = 1 Then
                FUNCSTACK(FUNCSP).Locals(localIndex).StrValue = STRINGEXPR()
                Exit Sub
            End If

            FUNCSTACK(FUNCSP).Locals(localIndex).IntValue = EXPRESSION()
            'Debug.Print "Line:" & CURLINE & " Token:" & TOK & " Function: IDSTMT"
            Exit Sub

        End If

    End If


    ' =================================================
    ' GLOBAL VARIABLE
    ' =================================================
    varIndex = FindVariable(VarName)
    
    If varIndex >= 0 Then

        If Variables(varIndex).isArray Then

            If isArrayAccess = 0 Then
                ErrorSTRING = "IDSTMT():ARRAY INDEX EXPECTED"
                Report ErrorSTRING, ThisFunction, LastFunction
                ERRORS = 1
                Exit Sub
            End If

            If arrayIndex < 0 Or arrayIndex > Variables(varIndex).arraySize Then
                ErrorSTRING = "IDSTMT():ARRAY INDEX OUT OF RANGE"
                Report ErrorSTRING, ThisFunction, LastFunction
                ERRORS = 1
                Exit Sub
            End If

            If Variables(varIndex).varType = 1 Then
                Variables(varIndex).StrArray(arrayIndex) = STRINGEXPR()
                Exit Sub
            End If

            Variables(varIndex).IntArray(arrayIndex) = EXPRESSION()
            Exit Sub

        End If

        If isArrayAccess <> 0 Then
            ErrorSTRING = "IDSTMT():VARIABLE IS NOT AN ARRAY"
            Report ErrorSTRING, ThisFunction, LastFunction
            ERRORS = 1
            Exit Sub
        End If

        If Variables(varIndex).varType = 1 Then
            Variables(varIndex).StrValue = STRINGEXPR()
            Exit Sub
        End If

        Variables(varIndex).IntValue = EXPRESSION()
        Exit Sub

    End If

    ErrorSTRING = "IDSTMT(): UNKNOWN VARIABLE " & "'" & VarName & "'"
    Report ErrorSTRING, ThisFunction, LastFunction
    ERRORS = 1
    
End Sub

Public Function FindVariable(VarName As String) As Integer
    LastFunction = ThisFunction
    ThisFunction = "FindVariable"
    
    Dim I As Integer

    ' ----------------------------------------
    ' GLOBALS
    ' ----------------------------------------
    For I = 0 To VarCount - 1
        If UCase$(Variables(I).Name) = UCase$(VarName) Then
            If Variables(I).IsDeclared Then
                FindVariable = I
                Exit Function
            End If
        End If
    Next I

    FindVariable = -1

End Function

'5/13/2026 - New version to support Arrays
Public Sub DeclareVariable( _
    VarName As String, _
    varType As Integer, _
    Optional isArray As Integer = 0, _
    Optional arraySize As Integer = 0)

    LastFunction = ThisFunction
    ThisFunction = "DeclareVariable"

    Dim varIndex As Integer

    varIndex = FindVariable(VarName)

    If varIndex = -1 Then
        varIndex = VarCount
        VarCount = VarCount + 1
    End If

    Variables(varIndex).Name = VarName
    Variables(varIndex).varType = varType
    Variables(varIndex).IsDeclared = True

    Variables(varIndex).isArray = isArray
    Variables(varIndex).arraySize = arraySize

    If isArray Then

        If varType = 0 Then

            ReDim Variables(varIndex).IntArray(arraySize)

        Else

            ReDim Variables(varIndex).StrArray(arraySize)

        End If

    Else

        If varType = 0 Then
            Variables(varIndex).IntValue = 0
        Else
            Variables(varIndex).StrValue = ""
        End If

    End If

End Sub

'5/14/2026
' ------------------------------------------------------------
' GetVariableValue
'
' Lookup order:
'   1. Current function locals
'   2. Global named variables
'   3. Legacy A-Z variables
' ------------------------------------------------------------
Public Function GetVariableValue( _
    ByVal VarName As String, _
    ByRef isString As Boolean) As Variant
    
    LastFunction = ThisFunction
    ThisFunction = "GetVariableValue"
    
    Dim varIndex As Integer
    Dim localIndex As Integer



    ' --------------------------------------------------------
    ' FUNCTION LOCALS (runtime stack frame)
    ' --------------------------------------------------------
    '5/20/2026
    'If FUNCSP >= 0 Then
    If FUNCSP > 0 Then

        'localIndex = FindLocalVariable(varName)
        localIndex = FindLocalVariable(FUNCSTACK(FUNCSP).FunctionIndex, VarName)

        If localIndex >= 0 Then

            If FUNCSTACK(FUNCSP).Locals(localIndex).varType = 1 Then
                isString = True
                GetVariableValue = FUNCSTACK(FUNCSP).Locals(localIndex).StrValue
            Else
                isString = False
                GetVariableValue = FUNCSTACK(FUNCSP).Locals(localIndex).IntValue
            End If

            Exit Function

        End If

    End If

    ' --------------------------------------------------------
    ' GLOBAL NAMED VARIABLES
    ' --------------------------------------------------------
    varIndex = FindVariable(VarName)

    If varIndex >= 0 Then

        If Variables(varIndex).varType = 1 Then
            isString = True
            GetVariableValue = Variables(varIndex).StrValue
        Else
            isString = False
            GetVariableValue = Variables(varIndex).IntValue
        End If

        Exit Function

    End If

    ' --------------------------------------------------------
    ' NOT FOUND
    ' --------------------------------------------------------
    isString = False
    GetVariableValue = 0

End Function

'5/18/2026
' ------------------------------------------------------------
' FIND LOCAL VARIABLE
' ------------------------------------------------------------
Public Function FindLocalVariable( _
    ByVal fnIndex As Integer, _
    ByVal VarName As String) As Integer

    LastFunction = ThisFunction
    ThisFunction = "FindLocalVariable"

    Dim I As Integer

    ' ----------------------------------------
    ' Active runtime frame
    ' ----------------------------------------
    If FUNCSP > 0 Then

        If FUNCSTACK(FUNCSP).FunctionIndex = fnIndex Then

            For I = 0 To FUNCSTACK(FUNCSP).LocalCount - 1

                If UCase$(FUNCSTACK(FUNCSP).Locals(I).Name) = UCase$(VarName) Then

                    FindLocalVariable = I
                    Exit Function

                End If

            Next I

        End If

    End If

    ' ----------------------------------------
    ' Static definition fallback
    ' ----------------------------------------
    For I = 0 To Functions(fnIndex).LocalCount - 1

        If UCase$(Functions(fnIndex).Locals(I).Name) = _
           UCase$(VarName) Then

            FindLocalVariable = I
            Exit Function

        End If

    Next I

    FindLocalVariable = -1

End Function

Public Sub SetVariableValue( _
    VarName As String, _
    Value As Variant, _
    isString As Boolean)

    LastFunction = ThisFunction
    ThisFunction = "SetVariableValue"

    Dim varIndex As Integer
    Dim localIndex As Integer

    ' -------------------------------------------------
    ' FUNCTION LOCAL VARIABLES FIRST (runtime frame)
    ' -------------------------------------------------
    If FUNCSP >= 0 Then

        'localIndex = FindLocalVariable(varName)
        localIndex = FindLocalVariable(FUNCSTACK(FUNCSP).FunctionIndex, VarName)
    
        If localIndex >= 0 Then

            If isString Then
                FUNCSTACK(FUNCSP).Locals(localIndex).StrValue = CStr(Value)
                FUNCSTACK(FUNCSP).Locals(localIndex).varType = 1
            Else
                FUNCSTACK(FUNCSP).Locals(localIndex).IntValue = CInt(Value)
                FUNCSTACK(FUNCSP).Locals(localIndex).varType = 0
            End If

            Exit Sub

        End If

    End If

    ' -------------------------------------------------
    ' GLOBAL VARIABLES
    ' -------------------------------------------------
    varIndex = FindVariable(VarName)

    If varIndex >= 0 Then

        If isString Then
            Variables(varIndex).StrValue = CStr(Value)
            Variables(varIndex).varType = 1
        Else
            Variables(varIndex).IntValue = CInt(Value)
            Variables(varIndex).varType = 0
        End If

        Exit Sub

    End If

End Sub

Function UBOUND_IMPL() As Integer

    Dim VarName As String
    Dim varIndex As Integer

    VarName = TOK
    varIndex = FindVariable(VarName)

    If varIndex < 0 Then
        ErrorSTRING = "UBOUND_IMPL():UNKNOWN ARRAY"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Function
    End If

    Call GETSYM

    UBOUND_IMPL = Variables(varIndex).arraySize

End Function

Function LBOUND_IMPL() As Integer
    LBOUND_IMPL = 0   ' since your arrays are 0-based right now
End Function

'5/22/2026
Sub AddLocalVariable(ByVal fnIndex As Integer, _
                     ByVal VarName As String, _
                     ByVal varType As Integer, _
                     ByVal isArray As Integer, _
                     ByVal arraySize As Integer)

    LastFunction = ThisFunction
    ThisFunction = "AddLocalVariable"

    Dim localIndex As Integer

    ' ----------------------------------------
    ' Already exists?
    ' ----------------------------------------
    localIndex = FindLocalVariable(fnIndex, VarName)

    If localIndex >= 0 Then
'5/22/2026 - This needs to be re-enabled... however the program is calling LOCAL twice which is causing
'the program to fail when it gets here.
'        ErrorSTRING= "LOCAL VARIABLE ALREADY EXISTS: " + varName
'        Report ErrorSTRING, ThisFunction, LastFunction
'        ERRORS = 1
        Exit Sub

    End If

    ' ----------------------------------------
    ' Bounds check
    ' ----------------------------------------
    If Functions(fnIndex).LocalCount >= MAX_FUNC_LOCALS Then

        ErrorSTRING = "ADDLOCALVARIABLE():TOO MANY LOCAL VARIABLES"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub

    End If

    localIndex = Functions(fnIndex).LocalCount

    ' ----------------------------------------
    ' Define local
    ' ----------------------------------------
    Functions(fnIndex).Locals(localIndex).Name = VarName
    Functions(fnIndex).Locals(localIndex).varType = varType
    Functions(fnIndex).Locals(localIndex).IsDeclared = 1

    Functions(fnIndex).Locals(localIndex).isArray = isArray
    Functions(fnIndex).Locals(localIndex).arraySize = arraySize

    ' ----------------------------------------
    ' Initialize storage
    ' ----------------------------------------
    If isArray = 1 Then

        ' arrays
        If varType = 0 Then
            ' integer array
            ' (assuming you already size these elsewhere)
        Else
            ' string array
        End If

    Else

        ' scalars
        If varType = 0 Then
            Functions(fnIndex).Locals(localIndex).IntValue = 0
        Else
            Functions(fnIndex).Locals(localIndex).StrValue = ""
        End If

    End If

    Functions(fnIndex).LocalCount = _
        Functions(fnIndex).LocalCount + 1

End Sub

Sub DumpState()

    LastFunction = ThisFunction
    ThisFunction = "DumpState"

    Dim I As Integer

    PRINTNL "--------------------------------"
    PRINTNL "STATE DUMP"
    PRINTNL "--------------------------------"

    PRINTNL "CURLINE = " & CURLINE
    PRINTNL "TEXTP   = " & TEXTP
    PRINTNL "TOK     = [" & TOK & "]"
    PRINTNL "TOKTYPE = " & CStr(TOKTYPE)
    PRINTNL "CH      = [" & ch & "]"
    PRINTNL "FUNCSP  = " & FUNCSP
    PRINTNL "CurrentFunction = " & CurrentFunction

    ' ----------------------------------------
    ' ACTIVE FUNCTION FRAME ONLY IF VALID
    ' ----------------------------------------
    If FUNCSP > 0 Then

        PRINTNL "--------------------------------"
        PRINTNL "ACTIVE FRAME"

        PRINTNL "FunctionIndex = " & FUNCSTACK(FUNCSP).FunctionIndex
        PRINTNL "LocalCount    = " & FUNCSTACK(FUNCSP).LocalCount

        For I = 0 To FUNCSTACK(FUNCSP).LocalCount - 1

            PRINTNL "  [" & I & "] " & _
                   FUNCSTACK(FUNCSP).Locals(I).Name & _
                   " Type=" & FUNCSTACK(FUNCSP).Locals(I).varType & _
                   " Int=" & FUNCSTACK(FUNCSP).Locals(I).IntValue & _
                   " Str=" & FUNCSTACK(FUNCSP).Locals(I).StrValue

        Next I

    Else

        PRINTNL "--------------------------------"
        PRINTNL "NO ACTIVE FUNCTION FRAME"

    End If

    PRINTNL "--------------------------------"

End Sub

