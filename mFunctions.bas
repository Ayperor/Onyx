Attribute VB_Name = "mFunctions"
Option Explicit

Global Const MAX_FUNC_LOCALS = 100

'------------------------------------------------------------------------------------------
'5/13/2026 - This is for DEF FN
Public Type FuncParam
    Name As String
    paramType As Integer ' 0=int, 1=string
End Type

Public Type UserFunction
    Name As String
    ReturnType As Integer ' 0=int, 1=string  2=void (NOT yet, but 3=array)
    ParamCount As Integer
    Params(10) As FuncParam

    IsSub As Integer

    StartLine As Integer
    EndLine As Integer
    IsDefined As Boolean
    
    '5/14/2026
    LocalCount As Integer
    Locals(MAX_FUNC_LOCALS) As Variable
End Type

Public Functions(100) As UserFunction
Public FuncCount As Integer

'------------------------------------------------------------------------------------------
'5/14/2026
Public CurrentFunction As Integer

Private ErrorSTRING As String
'5/14/2026
' ------------------------------------------------------------
' FUNCTION CALL SUPPORT
' ------------------------------------------------------------
Public Type CallFrame
    ReturnLine As Integer
    ReturnTextPos As Integer
    ReturnTok As String
    ReturnTokType As Integer
    'added because of an inconsistency
    FunctionIndex As Integer
End Type

Global FunctionReturnInt As Integer
Global FunctionReturnString As String

'Function Call Stack
Global CALLSTACK(100) As CallFrame
Global CALLSP As Integer
'

'5/14/2026
' ------------------------------------------------------------
' ACTIVE FUNCTION FRAME
' ------------------------------------------------------------
Public Type FunctionFrame

    FunctionIndex As Integer

    LocalCount As Integer
    Locals(100) As Variable

End Type

Public FUNCSTACK(32) As FunctionFrame
Public FUNCSP As Integer

'5/14/2026
' ------------------------------------------------------------
' PREPROCESS PROGRAM
'
' Scans:
' - DEF FN blocks
' - parameters
' - return types
' - local DIM variables
' - function boundaries
' ------------------------------------------------------------
Sub PREPROCESSPROGRAM()
    LastFunction = ThisFunction
    ThisFunction = "PREPROCESSPROGRAM"
    
    Dim saveLine As Integer
    Dim saveTextPos As Integer
    Dim saveTok As String
    Dim saveTokType As Integer

    Dim fnIndex As Integer
    Dim lineNum As Integer

    saveLine = CURLINE
    saveTextPos = TEXTP
    saveTok = TOK
    saveTokType = TOKTYPE

    FuncCount = 0
    
    '6/3/2026
    ConstCount = 0
    
    lineNum = 1

    Do While lineNum <= (MAX_LINES - 1)

        If PGM(lineNum) <> "" Then

            Call INITGETSYM(lineNum)
            
            '6/3/2026 This section works for our CONSTants.
            If MATCH("CONST") Then
            
                ParseConstDefinition
            
            End If
            
            'This is where we define Functions or Subs
            If MATCH("DEF") Then

                If MATCH("FN") Then

                    fnIndex = ParseFunctionDefinition()

                    If fnIndex >= 0 Then
                        lineNum = Functions(fnIndex).EndLine
                    End If
                
                ElseIf MATCH("SUB") Then
                     fnIndex = ParseSubDefinition()

                    If fnIndex >= 0 Then
                        lineNum = Functions(fnIndex).EndLine
                    End If
                End If

            End If

        End If

        lineNum = lineNum + 1

    Loop

    CURLINE = saveLine
    TEXTP = saveTextPos
    TOK = saveTok
    TOKTYPE = saveTokType

    If saveLine >= 1 And saveLine <= (MAX_LINES - 1) Then
        THELIN = PGM(saveLine)
    End If

End Sub

Public Sub CLEARFUNCTIONS()
    LastFunction = ThisFunction
    ThisFunction = "CLEARFUNCTIONS"
    
    Dim I As Integer
    Dim J As Integer

    ' ------------------------------------------------------------
    ' Clear functions
    ' ------------------------------------------------------------
    For I = 0 To 100

        Functions(I).Name = ""
        Functions(I).ReturnType = 0
        Functions(I).ParamCount = 0

        Functions(I).StartLine = 0
        Functions(I).EndLine = 0
        Functions(I).IsDefined = False

        Functions(I).LocalCount = 0

        ' --------------------------------------------------------
        ' Clear params
        ' --------------------------------------------------------
        For J = 0 To 10

            Functions(I).Params(J).Name = ""
            Functions(I).Params(J).paramType = 0

        Next J

        ' --------------------------------------------------------
        ' Clear locals
        ' --------------------------------------------------------
        For J = 0 To 100

            Functions(I).Locals(J).Name = ""
            Functions(I).Locals(J).varType = 0
            Functions(I).Locals(J).IntValue = 0
            Functions(I).Locals(J).StrValue = ""
            Functions(I).Locals(J).IsDeclared = False

            Functions(I).Locals(J).isArray = 0
            Functions(I).Locals(J).arraySize = 0

            Erase Functions(I).Locals(J).IntArray
            Erase Functions(I).Locals(J).StrArray

        Next J

    Next I

    FuncCount = 0

    ' ------------------------------------------------------------
    ' Clear function runtime stack
    ' ------------------------------------------------------------
    For I = 0 To 32

        FUNCSTACK(I).FunctionIndex = 0
        FUNCSTACK(I).LocalCount = 0

        For J = 0 To 100

            FUNCSTACK(I).Locals(J).Name = ""
            FUNCSTACK(I).Locals(J).varType = 0
            FUNCSTACK(I).Locals(J).IntValue = 0
            FUNCSTACK(I).Locals(J).StrValue = ""
            FUNCSTACK(I).Locals(J).IsDeclared = False

            FUNCSTACK(I).Locals(J).isArray = 0
            FUNCSTACK(I).Locals(J).arraySize = 0

            Erase FUNCSTACK(I).Locals(J).IntArray
            Erase FUNCSTACK(I).Locals(J).StrArray

        Next J

    Next I

    FUNCSP = 0

    ' ------------------------------------------------------------
    ' Clear call stack
    ' ------------------------------------------------------------
    For I = 0 To 100

        CALLSTACK(I).ReturnLine = 0
        CALLSTACK(I).ReturnTextPos = 0
        CALLSTACK(I).ReturnTok = ""
        CALLSTACK(I).ReturnTokType = 0
        CALLSTACK(I).FunctionIndex = 0

    Next I

    CALLSP = 0

    ' ------------------------------------------------------------
    ' Clear current function state
    ' ------------------------------------------------------------
    'CurrentFunction = 0
    CurrentFunction = -1
    
    FunctionReturnInt = 0
    FunctionReturnString = ""

End Sub

'5/14/2026
' ------------------------------------------------------------
' FUNCTION LOOKUP
' ------------------------------------------------------------
Public Function FindFunction(ByVal fName As String) As Integer
    LastFunction = ThisFunction
    ThisFunction = "FindFunction"

    Dim I As Integer

    For I = 0 To FuncCount - 1
        If UCase$(Functions(I).Name) = UCase$(fName) Then
            If Functions(I).IsDefined Then
                FindFunction = I
                Exit Function
            End If
        End If
    Next I

    FindFunction = -1

End Function

'5/14/2026
' ------------------------------------------------------------
' ADD LOCAL VARIABLE TO FUNCTION
' ------------------------------------------------------------
Public Sub AddFunctionLocal( _
    ByVal fnIndex As Integer, _
    ByVal VarName As String, _
    ByVal varType As Integer)

    LastFunction = ThisFunction
    ThisFunction = "AddFunctionLocal"

    Dim localIndex As Integer

    localIndex = Functions(fnIndex).LocalCount

    Functions(fnIndex).Locals(localIndex).Name = VarName
    Functions(fnIndex).Locals(localIndex).varType = varType
    Functions(fnIndex).Locals(localIndex).IsDeclared = True

    Functions(fnIndex).LocalCount = Functions(fnIndex).LocalCount + 1

End Sub

'5/18/2026
' ------------------------------------------------------------
' PARSE FUNCTION DEFINITION
' ------------------------------------------------------------
Function ParseFunctionDefinition() As Integer
    LastFunction = ThisFunction
    ThisFunction = "ParseFunctionDefinition"
    
    Dim fnIndex As Integer
    Dim fnName As String

    Dim VarName As String
    Dim varType As Integer

    Dim scanLine As Integer

    fnName = TOK
    Call GETSYM

    fnIndex = FuncCount

    FuncCount = FuncCount + 1

    Functions(fnIndex).Name = fnName
    Functions(fnIndex).IsDefined = True

    ' -------------------------------------------------
    ' PARAMETERS
    ' -------------------------------------------------
    Call EXPECT("(")

    Do While TOK <> ")"

        VarName = TOK
        Call GETSYM

        Call EXPECT("AS")

        If UCase$(TOK) = "STRING" Then
            varType = 1
        Else
            varType = 0
        End If

        Functions(fnIndex).Params( _
            Functions(fnIndex).ParamCount).Name = VarName

        Functions(fnIndex).Params( _
            Functions(fnIndex).ParamCount).paramType = varType

        Functions(fnIndex).ParamCount = _
            Functions(fnIndex).ParamCount + 1

        ' -------------------------------------------------
        ' Parameters are local variables
        ' -------------------------------------------------
        Call AddFunctionLocal( _
            fnIndex, _
            VarName, _
            varType)

        Call GETSYM

        If TOK <> ")" Then
            Call EXPECT(",")
        End If

    Loop

    Call EXPECT(")")

    ' -------------------------------------------------
    ' RETURN TYPE
    ' -------------------------------------------------
    Call EXPECT("AS")

    If UCase$(TOK) = "STRING" Then
        Functions(fnIndex).ReturnType = 1
    Else
        Functions(fnIndex).ReturnType = 0
    End If

    ' -------------------------------------------------
    ' Add function name as return variable
    '
    ' Example:
    ' DEF FN LEFT(...) AS STRING
    '
    ' LEFT becomes the return variable
    ' -------------------------------------------------
    Call AddFunctionLocal( _
        fnIndex, _
        fnName, _
        Functions(fnIndex).ReturnType)

    Call GETSYM

    ' -------------------------------------------------
    ' BODY START
    ' -------------------------------------------------
    Functions(fnIndex).StartLine = CURLINE + 1

    ' -------------------------------------------------
    ' SCAN BODY
    ' -------------------------------------------------
    scanLine = CURLINE + 1

    Do While scanLine <= (MAX_LINES - 1)

        If PGM(scanLine) <> "" Then

            Call INITGETSYM(scanLine)

            ' -----------------------------------------
            ' END FN
            ' -----------------------------------------
            If MATCH("END") Then

                If MATCH("FN") Then

                    Functions(fnIndex).EndLine = scanLine

                    ParseFunctionDefinition = fnIndex

                    Exit Function

                End If

            End If

            ' -----------------------------------------
            ' LOCAL DIM
            ' -----------------------------------------
            If MATCH("DIM") Then

                VarName = TOK
                Call GETSYM

                If MATCH("AS") Then

                    If UCase$(TOK) = "STRING" Then
                        varType = 1
                    Else
                        varType = 0
                    End If

                    Call AddFunctionLocal( _
                        fnIndex, _
                        VarName, _
                        varType)

                End If

            End If

        End If

        scanLine = scanLine + 1

    Loop

    ErrorSTRING = "FUNCTION " & fnName & " MISSING END FN"
    Report ErrorSTRING, ThisFunction, LastFunction
    ERRORS = 1

    ParseFunctionDefinition = -1

End Function

'5/31/2026 - total test code.
Function ParseSubDefinition() As Integer
    LastFunction = ThisFunction
    ThisFunction = "ParseSubDefinition"

    Dim fnIndex As Integer
    Dim fnName As String

    Dim VarName As String
    Dim varType As Integer

    Dim scanLine As Integer

    fnName = TOK
    Call GETSYM

    fnIndex = FuncCount

    FuncCount = FuncCount + 1

    Functions(fnIndex).Name = fnName
    Functions(fnIndex).IsDefined = True

    Functions(fnIndex).IsSub = 1
    Functions(fnIndex).ReturnType = -1

    ' -------------------------------------------------
    ' PARAMETERS
    ' -------------------------------------------------
    Call EXPECT("(")

    Do While TOK <> ")"

        VarName = TOK
        Call GETSYM

        Call EXPECT("AS")

        If UCase$(TOK) = "STRING" Then
            varType = 1
        Else
            varType = 0
        End If

        Functions(fnIndex).Params( _
            Functions(fnIndex).ParamCount).Name = VarName

        Functions(fnIndex).Params( _
            Functions(fnIndex).ParamCount).paramType = varType

        Functions(fnIndex).ParamCount = _
            Functions(fnIndex).ParamCount + 1

        ' -------------------------------------------------
        ' Parameters are local variables
        ' -------------------------------------------------
        Call AddFunctionLocal( _
            fnIndex, _
            VarName, _
            varType)

        Call GETSYM

        If TOK <> ")" Then
            Call EXPECT(",")
        End If

    Loop

    Call EXPECT(")")

    ' -------------------------------------------------
    ' BODY START
    ' -------------------------------------------------
    Functions(fnIndex).StartLine = CURLINE + 1

    ' -------------------------------------------------
    ' SCAN BODY
    ' -------------------------------------------------
    scanLine = CURLINE + 1

    Do While scanLine <= (MAX_LINES - 1)

        If PGM(scanLine) <> "" Then

            Call INITGETSYM(scanLine)

            ' -----------------------------------------
            ' END SUB
            ' -----------------------------------------
            If MATCH("END") Then

                If MATCH("SUB") Then

                    Functions(fnIndex).EndLine = scanLine

                    ParseSubDefinition = fnIndex

                    Exit Function

                End If

            End If

            ' -----------------------------------------
            ' LOCAL DIM
            ' -----------------------------------------
            If MATCH("DIM") Then

                VarName = TOK
                Call GETSYM

                If MATCH("AS") Then

                    If UCase$(TOK) = "STRING" Then
                        varType = 1
                    Else
                        varType = 0
                    End If

                    Call AddFunctionLocal( _
                        fnIndex, _
                        VarName, _
                        varType)

                End If

            End If

        End If

        scanLine = scanLine + 1

    Loop

    ErrorSTRING = "SUB " & fnName & " MISSING END SUB"
    Report ErrorSTRING, ThisFunction, LastFunction
    ERRORS = 1

    ParseSubDefinition = -1

End Function

'5/18/2026
' ------------------------------------------------------------
' CALLINTFUNCTION
' ------------------------------------------------------------
Function CallintFunction(ByVal fnIndex As Integer) As Integer
    LastFunction = ThisFunction
    ThisFunction = "CallintFunction"
    
    Dim argInt(10) As Integer
    Dim argStr(10) As String

    Dim I As Integer
    Dim saveLine As Integer
    Dim saveTextPos As Integer
    Dim saveTok As String
    Dim saveTokType As Integer
    Dim saveCH As String

    Dim localIndex As Integer
    Dim returnValue As Integer
    Dim saveCurrentFunction As Integer

    ' ----------------------------------------
    ' Save execution state
    ' ----------------------------------------
    saveLine = CURLINE
    saveTextPos = TEXTP
    saveTok = TOK
    saveTokType = TOKTYPE
    saveCH = ch
    
    saveCurrentFunction = CurrentFunction
    CurrentFunction = fnIndex

    ' ----------------------------------------
    ' Skip function name
    ' ----------------------------------------
    Call GETSYM
    Call EXPECT("(")

    ' ----------------------------------------
    ' Parse arguments
    ' ----------------------------------------
    For I = 0 To Functions(fnIndex).ParamCount - 1

        If Functions(fnIndex).Params(I).paramType = 1 Then
            argStr(I) = STRINGEXPR()
        Else
            argInt(I) = EXPRESSION()
        End If

        If I < Functions(fnIndex).ParamCount - 1 Then
            Call EXPECT(",")
        End If

    Next I

    Call EXPECT(")")

    If ERRORS <> 0 Then
        Exit Function
    End If
    ' ----------------------------------------
    ' STACK PUSH (FIXED ORDER + SAFETY)
    ' ----------------------------------------
    If FUNCSP >= 32 Then
        ErrorSTRING = "CALLINTFUNCTION():FUNCTION STACK OVERFLOW"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Function
    End If

    FUNCSP = FUNCSP + 1

    FUNCSTACK(FUNCSP).FunctionIndex = fnIndex
    FUNCSTACK(FUNCSP).LocalCount = Functions(fnIndex).LocalCount

    ' ----------------------------------------
    ' Initialize runtime locals
    ' ----------------------------------------
    For I = 0 To Functions(fnIndex).LocalCount - 1

        FUNCSTACK(FUNCSP).Locals(I).Name = Functions(fnIndex).Locals(I).Name
        FUNCSTACK(FUNCSP).Locals(I).varType = Functions(fnIndex).Locals(I).varType
        FUNCSTACK(FUNCSP).Locals(I).IsDeclared = Functions(fnIndex).Locals(I).IsDeclared

        FUNCSTACK(FUNCSP).Locals(I).IntValue = 0
        FUNCSTACK(FUNCSP).Locals(I).StrValue = ""

    Next I

    ' ----------------------------------------
    ' Copy arguments into runtime locals
    ' ----------------------------------------
    For I = 0 To Functions(fnIndex).ParamCount - 1

        '5/20/2026
        'localIndex = FindLocalVariable(fnIndex, Functions(fnIndex).Params(i).Name)
        localIndex = I

        If localIndex >= 0 Then

            If Functions(fnIndex).Params(I).paramType = 1 Then
                FUNCSTACK(FUNCSP).Locals(localIndex).StrValue = argStr(I)
            Else
                FUNCSTACK(FUNCSP).Locals(localIndex).IntValue = argInt(I)
            End If

        End If

    Next I

    returnValue = 0

    ' ----------------------------------------
    ' Execute function body
    ' ----------------------------------------
    InFunctionScope = 1
    Call INITGETSYM(Functions(fnIndex).StartLine)

    Do While CURLINE <= Functions(fnIndex).EndLine

        If TOK = "" Then
            Call INITGETSYM(CURLINE + 1)
        Else

            If MATCH("END") Then
                If MATCH("FN") Then
                    InFunctionScope = 0
                    Exit Do
                End If
            End If
'
            EXECSTMT
'            Debug.Print "SaveLine:" & saveLine & " Text Pos:" & saveTextPos & " TOK:" & saveTok
'            Debug.Print "Cur Line:" & CURLINE & " Text Pos:" & TEXTP & " TOK:" & saveTok
'
        End If

        If ERRORS <> 0 Then
            Exit Do
        End If
    Loop

    ' ----------------------------------------
    ' FIXED: return from ACTIVE FRAME (NOT definition table)
    ' ----------------------------------------
    localIndex = FindLocalVariable(fnIndex, Functions(fnIndex).Name)

    If localIndex >= 0 Then
        returnValue = FUNCSTACK(FUNCSP).Locals(localIndex).IntValue
    End If

    ' ----------------------------------------
    ' POP FRAME
    ' ----------------------------------------
    FUNCSP = FUNCSP - 1

    ' ----------------------------------------
    ' Restore state
    ' ----------------------------------------
    CURLINE = saveLine
    TEXTP = saveTextPos
    TOK = saveTok
    TOKTYPE = saveTokType
    ch = saveCH
    
    THELIN = PGM(CURLINE)
    CurrentFunction = saveCurrentFunction

    CallintFunction = returnValue

End Function
'5/18/2026
Function CallStringFunction(ByVal fnIndex As Integer) As String
    LastFunction = ThisFunction
    ThisFunction = "CallStringFunction"
    
    Dim argInt(10) As Integer
    Dim argStr(10) As String

    Dim I As Integer
    Dim saveLine As Integer
    Dim saveTextPos As Integer
    Dim saveTok As String
    Dim saveTokType As Integer
    Dim saveCH As String
    
    Dim localIndex As Integer
    Dim returnValue As String
    Dim saveCurrentFunction As Integer

    ' ----------------------------------------
    ' Save execution state
    ' ----------------------------------------
    saveLine = CURLINE
    saveTextPos = TEXTP
    saveTok = TOK
    saveTokType = TOKTYPE
    saveCH = ch
    
    saveCurrentFunction = CurrentFunction
    CurrentFunction = fnIndex

    ' ----------------------------------------
    ' Skip function name
    ' ----------------------------------------
    Call GETSYM
    Call EXPECT("(")
    'Debug.Print "Line:" & CURLINE & " Token:" & TOK & " Expect:" & "(" & " Cur Funct:" & CurrentFunction

    ' ----------------------------------------
    ' Parse arguments
    ' ----------------------------------------
    For I = 0 To Functions(fnIndex).ParamCount - 1

        If Functions(fnIndex).Params(I).paramType = 1 Then
            argStr(I) = STRINGEXPR()
        Else
            argInt(I) = EXPRESSION()
        End If

        If I < Functions(fnIndex).ParamCount - 1 Then
            'Debug.Print "Line:" & CURLINE & " Token:" & TOK & " Expect:" & "," & " Cur Funct:" & CurrentFunction
            '
            Call EXPECT(",")
        End If

    Next I

    Call EXPECT(")")
    If ERRORS <> 0 Then
        Exit Function
    End If

    ' ----------------------------------------
    ' STACK PUSH (FIXED ORDER + SAFETY)
    ' ----------------------------------------
    If FUNCSP >= 32 Then
        ErrorSTRING = "CALLSTRINGFUNCTION():FUNCTION STACK OVERFLOW"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Function
    End If

    FUNCSP = FUNCSP + 1

    FUNCSTACK(FUNCSP).FunctionIndex = fnIndex
    FUNCSTACK(FUNCSP).LocalCount = Functions(fnIndex).LocalCount

    ' ----------------------------------------
    ' Initialize runtime locals
    ' ----------------------------------------
    For I = 0 To Functions(fnIndex).LocalCount - 1

        FUNCSTACK(FUNCSP).Locals(I).Name = Functions(fnIndex).Locals(I).Name
        FUNCSTACK(FUNCSP).Locals(I).varType = Functions(fnIndex).Locals(I).varType
        FUNCSTACK(FUNCSP).Locals(I).IsDeclared = Functions(fnIndex).Locals(I).IsDeclared

        FUNCSTACK(FUNCSP).Locals(I).IntValue = 0
        FUNCSTACK(FUNCSP).Locals(I).StrValue = ""

    Next I

    ' ----------------------------------------
    ' Copy arguments into runtime locals
    ' ----------------------------------------
    For I = 0 To Functions(fnIndex).ParamCount - 1

        '5/20/2026
        'localIndex = FindLocalVariable(fnIndex, Functions(fnIndex).Params(i).Name)
        localIndex = I
        
        If localIndex >= 0 Then

            If Functions(fnIndex).Params(I).paramType = 1 Then
                FUNCSTACK(FUNCSP).Locals(localIndex).StrValue = argStr(I)
            Else
                FUNCSTACK(FUNCSP).Locals(localIndex).IntValue = argInt(I)
            End If

        End If

    Next I

    returnValue = ""

    ' ----------------------------------------
    ' Execute function body
    ' ----------------------------------------
    InFunctionScope = 1
    Call INITGETSYM(Functions(fnIndex).StartLine)

    Do While CURLINE <= Functions(fnIndex).EndLine

        If TOK = "" Then
            Call INITGETSYM(CURLINE + 1)
        Else

            If MATCH("END") Then
                If MATCH("FN") Then
                    InFunctionScope = 0
                    Exit Do
                End If
            End If

            EXECSTMT
        End If

        If ERRORS <> 0 Then
            '
            Exit Do
        End If
    Loop

    ' ----------------------------------------
    ' FIXED: return from ACTIVE FRAME
    ' ----------------------------------------
    localIndex = FindLocalVariable(fnIndex, Functions(fnIndex).Name)

    If localIndex >= 0 Then
        returnValue = FUNCSTACK(FUNCSP).Locals(localIndex).StrValue
    End If

    ' ----------------------------------------
    ' POP FRAME
    ' ----------------------------------------
    FUNCSP = FUNCSP - 1

    ' ----------------------------------------
    ' Restore state
    ' ----------------------------------------
    CURLINE = saveLine
    TEXTP = saveTextPos
    TOK = saveTok
    TOKTYPE = saveTokType
    ch = saveCH
    
    THELIN = PGM(CURLINE)
    CurrentFunction = saveCurrentFunction

    CallStringFunction = returnValue

End Function

'5/31/2026
'-------------------------------------------------
' SUB CALL (VOID FUNCTION EXECUTOR)
'-------------------------------------------------
Sub CallSubFunction(ByVal fnIndex As Integer)
    LastFunction = ThisFunction
    ThisFunction = "CallSub"
    
    Dim argInt(10) As Integer
    Dim argStr(10) As String

    Dim I As Integer
    Dim saveLine As Integer
    Dim saveTextPos As Integer
    Dim saveTok As String
    Dim saveTokType As Integer
    Dim saveCH As String

    Dim localIndex As Integer
    Dim saveCurrentFunction As Integer

    ' ----------------------------------------
    ' Save execution state
    ' ----------------------------------------
    saveLine = CURLINE
    saveTextPos = TEXTP
    saveTok = TOK
    saveTokType = TOKTYPE
    saveCH = ch

    saveCurrentFunction = CurrentFunction
    CurrentFunction = fnIndex

    ' ----------------------------------------
    ' Skip SUB name
    ' ----------------------------------------
    Call GETSYM
    Call EXPECT("(")

    ' ----------------------------------------
    ' Parse arguments
    ' ----------------------------------------
    For I = 0 To Functions(fnIndex).ParamCount - 1

        If Functions(fnIndex).Params(I).paramType = 1 Then
            argStr(I) = STRINGEXPR()
        Else
            argInt(I) = EXPRESSION()
        End If

        If I < Functions(fnIndex).ParamCount - 1 Then
            Call EXPECT(",")
        End If

    Next I

    Call EXPECT(")")

    If ERRORS <> 0 Then Exit Sub

    ' ----------------------------------------
    ' STACK PUSH
    ' ----------------------------------------
    If FUNCSP >= 32 Then
        ErrorSTRING = "CALLSUBFUNCTION():FUNCTION STACK OVERFLOW"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    FUNCSP = FUNCSP + 1

    FUNCSTACK(FUNCSP).FunctionIndex = fnIndex
    FUNCSTACK(FUNCSP).LocalCount = Functions(fnIndex).LocalCount

    ' ----------------------------------------
    ' Initialize runtime locals
    ' ----------------------------------------
    For I = 0 To Functions(fnIndex).LocalCount - 1

        FUNCSTACK(FUNCSP).Locals(I).Name = Functions(fnIndex).Locals(I).Name
        FUNCSTACK(FUNCSP).Locals(I).varType = Functions(fnIndex).Locals(I).varType
        FUNCSTACK(FUNCSP).Locals(I).IsDeclared = Functions(fnIndex).Locals(I).IsDeclared

        FUNCSTACK(FUNCSP).Locals(I).IntValue = 0
        FUNCSTACK(FUNCSP).Locals(I).StrValue = ""

    Next I

    ' ----------------------------------------
    ' Copy arguments into runtime locals
    ' ----------------------------------------
    For I = 0 To Functions(fnIndex).ParamCount - 1

        localIndex = I

        If localIndex >= 0 Then

            If Functions(fnIndex).Params(I).paramType = 1 Then
                FUNCSTACK(FUNCSP).Locals(localIndex).StrValue = argStr(I)
            Else
                FUNCSTACK(FUNCSP).Locals(localIndex).IntValue = argInt(I)
            End If

        End If

    Next I

    ' ----------------------------------------
    ' Execute SUB body
    ' ----------------------------------------
    InFunctionScope = 1
    Call INITGETSYM(Functions(fnIndex).StartLine)

    Do While CURLINE <= Functions(fnIndex).EndLine

        If TOK = "" Then
            Call INITGETSYM(CURLINE + 1)
        Else

            ' STOP ON END SUB
            If MATCH("END") Then
                If MATCH("SUB") Then
                    InFunctionScope = 0
                    Exit Do
                End If
            End If

            EXECSTMT
        End If

        If ERRORS <> 0 Then Exit Do

    Loop

    ' ----------------------------------------
    ' POP FRAME
    ' ----------------------------------------
    FUNCSP = FUNCSP - 1

    ' ----------------------------------------
    ' Restore state
    ' ----------------------------------------
    CURLINE = saveLine
    TEXTP = saveTextPos
    TOK = saveTok
    TOKTYPE = saveTokType
    ch = saveCH

    THELIN = PGM(CURLINE)
    CurrentFunction = saveCurrentFunction

End Sub
