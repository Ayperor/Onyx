Option Explicit
'I believe this version is just before we attempted to fix the global/local chaos that 'could' 
'happen.
'
'
Private Declare Sub Sleep Lib "kernel32" (Optional ByVal dwMilliseconds As Long = 1)

Public Const QTRUE = 1
Public Const QFALSE = 0

Public Enum TokenTypes
    TOK_NONE = 0
    TOK_IDENT = 1
    TOK_NUMBER = 2
    TOK_STRING = 3
    TOK_SYMBOL = 4
End Enum

Dim TOKTYPE As Integer

Public DEBUGTRACE As Integer

'5/13/2026 - Adding FOR/Next... stack
Dim FORSTACK(100) As Integer
Dim FORVAR(100) As String
Dim FORLIMIT(100) As Integer
Dim FORSP As Integer
Dim FORSTEP(100) As Integer
Dim FORDEPTH As Integer
'

Dim DQ As String
Dim THELIN, ch, TOK As String
Dim PGM(2000) As String

Dim VARS(26) As Integer, CURLINE As Integer, NUM As Integer
Dim TEXTP As Integer, ERRORS As Integer

'Added for gosub/return not needed for now...
Dim GOSUBSTACK(100) As Integer
Dim GOSUBSP As Integer

' ------------------------------------------------------------
' New Variable System for Named Variables
' ------------------------------------------------------------
Public Type Variable
    Name As String
    varType As Integer  ' 0 = integer, 1 = string
    IntValue As Integer
    strValue As String
    IsDeclared As Boolean
    '5/13/2026 - Added below for array support
    isArray As Integer
    arraySize As Integer
    'ArraySize2 As Integer
    IntArray() As Integer
    StrArray() As String
End Type
'------------------------------------------------------------------------------------------
'5/13/2026 - This is for DEF FN
Public Type FuncParam
    Name As String
    paramType As Integer ' 0=int, 1=string
End Type

Public Type UserFunction
    Name As String
    ReturnType As Integer ' 0=int, 1=string
    ParamCount As Integer
    Params(10) As FuncParam

    StartLine As Integer
    EndLine As Integer
    IsDefined As Boolean
    
    '5/14/2026
    LocalCount As Integer
    Locals(100) As Variable
End Type

Public Functions(100) As UserFunction
Public FuncCount As Integer
'------------------------------------------------------------------------------------------

'5/14/2026
' ------------------------------------------------------------
' FUNCTION CALL SUPPORT
' ------------------------------------------------------------
Public Type CallFrame
    ReturnLine As Integer
    ReturnTextPos As Integer
    ReturnTok As String
    ReturnTokType As Integer
End Type

Dim CALLSTACK(100) As CallFrame
Dim CALLSP As Integer

Dim FunctionReturnInt As Integer
Dim FunctionReturnString As String
'


' Variable table to store named variables
Public Variables(100) As Variable
Public VarCount As Integer

' DIM statement parsing functions
Public Function FindVariable(varName As String) As Integer
    Dim i As Integer
    For i = 0 To VarCount - 1
        If Variables(i).Name = varName And Variables(i).IsDeclared Then
            FindVariable = i
            Exit Function
        End If
    Next i
    FindVariable = -1
End Function

'5/13/2026 - New version to support Arrays
Public Sub DeclareVariable( _
    varName As String, _
    varType As Integer, _
    Optional isArray As Integer = 0, _
    Optional arraySize As Integer = 0)

    Dim varIndex As Integer

    varIndex = FindVariable(varName)

    If varIndex = -1 Then
        varIndex = VarCount
        VarCount = VarCount + 1
    End If

    Variables(varIndex).Name = varName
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
            Variables(varIndex).strValue = ""
        End If

    End If

End Sub

' ------------------------------------------------------------
' Variable Assignment and Retrieval Functions
' ------------------------------------------------------------
Public Function GetVariableValue(varName As String, isString As Boolean) As Variant
    ' First check if it's a named variable
    Dim varIndex As Integer
    varIndex = FindVariable(varName)

    If varIndex >= 0 Then
        ' Return named variable value
        If Variables(varIndex).varType = 1 Then ' String variable
            isString = True
            GetVariableValue = Variables(varIndex).strValue
        Else ' Integer variable
            isString = False
            GetVariableValue = Variables(varIndex).IntValue
        End If
        Exit Function
    End If

    ' If not found, check A-Z variables
    If Len(varName) = 1 And varName >= "A" And varName <= "Z" Then
        varIndex = Asc(varName) - Asc("A")
        GetVariableValue = VARS(varIndex)
        isString = False
        Exit Function
    End If

    ' Variable not found
    GetVariableValue = 0
    isString = False
End Function

Public Sub SetVariableValue(varName As String, value As Variant, isString As Boolean)
    ' First check if it's a named variable
    Dim varIndex As Integer
    varIndex = FindVariable(varName)

    If varIndex >= 0 Then
        ' Set named variable value
        If isString Then
            Variables(varIndex).strValue = CStr(value)
        Else
            Variables(varIndex).IntValue = CInt(value)
        End If
        Exit Sub
    End If

    ' If not found, check A-Z variables
    If Len(varName) = 1 And varName >= "A" And varName <= "Z" Then
        varIndex = Asc(varName) - Asc("A")
        VARS(varIndex) = CInt(value)
    End If
End Sub

'5/14/2026
' ------------------------------------------------------------
' FUNCTION LOOKUP
' ------------------------------------------------------------
Public Function FindFunction(ByVal fname As String) As Integer
    Dim i As Integer

    For i = 0 To FuncCount - 1
        If UCase$(Functions(i).Name) = UCase$(fname) Then
            If Functions(i).IsDefined Then
                FindFunction = i
                Exit Function
            End If
        End If
    Next i

    FindFunction = -1

End Function

'5/14/2026
' ------------------------------------------------------------
' ADD LOCAL VARIABLE TO FUNCTION
' ------------------------------------------------------------
Public Sub AddFunctionLocal( _
    ByVal fnIndex As Integer, _
    ByVal varName As String, _
    ByVal varType As Integer)

    Dim localIndex As Integer

    localIndex = Functions(fnIndex).LocalCount

    Functions(fnIndex).Locals(localIndex).Name = varName
    Functions(fnIndex).Locals(localIndex).varType = varType
    Functions(fnIndex).Locals(localIndex).IsDeclared = True

    Functions(fnIndex).LocalCount = Functions(fnIndex).LocalCount + 1

End Sub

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

    lineNum = 1

    Do While lineNum <= 1999

        If PGM(lineNum) <> "" Then

            Call INITGETSYM(lineNum)

'            If MATCH("DEF") Then
'                If MATCH("FN") Then
'                    fnIndex = ParseFunctionDefinition()
'                    If fnIndex >= 0 Then
'                        lineNum = Functions(fnIndex).EndLine
'                    End If
'                End If
'            End If

        End If

        lineNum = lineNum + 1

    Loop

    CURLINE = saveLine
    TEXTP = saveTextPos
    TOK = saveTok
    TOKTYPE = saveTokType

    If saveLine >= 1 And saveLine <= 1999 Then
        THELIN = PGM(saveLine)
    End If

End Sub

'5/14/2026
' ------------------------------------------------------------
' PARSE FUNCTION DEFINITION
' ------------------------------------------------------------
Function ParseFunctionDefinition() As Integer

    Dim fnIndex As Integer
    Dim fnName As String

    Dim varName As String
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

        varName = TOK
        Call GETSYM

        Call EXPECT("AS")

        If UCase$(TOK) = "STRING" Then
            varType = 1
        Else
            varType = 0
        End If

        Functions(fnIndex).Params( _
            Functions(fnIndex).ParamCount).Name = varName

        Functions(fnIndex).Params( _
            Functions(fnIndex).ParamCount).paramType = varType

        Functions(fnIndex).ParamCount = _
            Functions(fnIndex).ParamCount + 1

        ' parameters are locals
        Call AddFunctionLocal(fnIndex, varName, varType)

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

    Call GETSYM

    ' -------------------------------------------------
    ' BODY START
    ' -------------------------------------------------
    Functions(fnIndex).StartLine = CURLINE + 1

    ' -------------------------------------------------
    ' SCAN BODY
    ' -------------------------------------------------
    scanLine = CURLINE + 1

    Do While scanLine <= 1999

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

                varName = TOK
                Call GETSYM

                If MATCH("AS") Then

                    If UCase$(TOK) = "STRING" Then
                        varType = 1
                    Else
                        varType = 0
                    End If

                    Call AddFunctionLocal( _
                        fnIndex, _
                        varName, _
                        varType)

                End If

            End If

        End If

        scanLine = scanLine + 1

    Loop

    BPRINT "FUNCTION " & fnName & " MISSING END FN"

    ERRORS = 1

    ParseFunctionDefinition = -1

End Function

' Main code continues below...

'
'Initialize_Debug_Console(True): True uses the debugging console
'
'Initialize_Debug_Console(False): Runs the command prompt.

Sub Main()
    DQ = Chr(34)
    Call Initialize_Debug_Console(True)
    Call InitVariableSystem  ' Initialize the new variable system
    'BPRINT does not automatically use CR so they must be added when needed.
    BPRINT "Intrprtr Version " + Str$(App.Major) & "." + Str$(App.Minor) + "." + Str$(App.Revision)
    BPRINT "A small BASIC interpreter."
    Do
        ERRORS = 0
        LINE_INPUT "READY> ;", PGM(0)
        
        If PGM(0) <> "" Then
            Call INITGETSYM(0)
            If IsDigit(Left(TOK, 1)) Then
                Call VALIDLINENUM
                PGM(NUM) = Mid$(PGM(0), TEXTP, Len(PGM(0)) - TEXTP + 1)
            Else
                Call DOCMD
            End If
        End If
    Loop
End Sub

Function MATCH%(s As String)
    MATCH% = 0
    If UCase(TOK) = s Then
        MATCH% = 1
        Call GETSYM
    End If
End Function

Function ADDEXPR%()
    Dim n
    n = TERM%
ADDEL:
    If TOK = "+" Then
        Call GETSYM
        n = n + TERM%
        GoTo ADDEL
    End If
    If TOK = "-" Then
        Call GETSYM
        n = n - TERM%
        GoTo ADDEL
    End If
    ADDEXPR% = n
End Function

Sub CLEARVARS()
    Dim i As Integer
    For i = 1 To 26
        VARS(i) = 0
    Next i
End Sub

Sub DOCMD()
'
'for the vb version of this I can use Dbg to interogate any command.  DoCMD is the start of each command.
'Dbg sits in the modSupport.bas
'
'Syntax: Dbg s1, s2, s3
'
'
'
    Dim i As Integer
AGAIN:
    
    If ERRORS <> 0 Then Exit Sub
    While TOK = ""
        If CURLINE = 0 Or CURLINE >= 1999 Then
            Exit Sub
        End If
        Call INITGETSYM(CURLINE + 1)
    Wend
    
    Dbg Str$(CURLINE), "Sub DOCMD()", TOK
    
    If MATCH("CLS") Then
        CLS
        GoTo AGAIN
        
    End If
    If MATCH("END") Then
        Exit Sub
    End If
    
    If MATCH("STOP") Then
'        This will pause execution when it's complete.
        BPRINT ("PROGRAM SUSPENDED, TYPE RESUME <LINENUMBER> TO CONTINUE")
        Exit Sub
    End If
    
'    If MATCH("STOP") Then
'        ProgramPaused = 1
'        ResumeLine = CURLINE + 1
'        BPRINT "PROGRAM SUSPENDED"
'        Exit Sub
'    End If
    
    If MATCH("RESUME") Then
'        This will have to be changed as RESUME is used with On Error
        Call GOTOSTMT
        GoTo AGAIN
    End If

If MATCH("DEF") Then
    If MATCH("FN") Then
        ' skip function body during execution
        Do While CURLINE <= 1999
            If TOK = "" Then
                Call INITGETSYM(CURLINE + 1)
            Else
                If MATCH("END") Then
                    If MATCH("FN") Then
                        GoTo AGAIN
                    End If
                End If
                Call SKIPTOEOL
            End If
        Loop
    End If
End If


    If MATCH("NEW") Then
        Call CLEARVARS
        For i = 1 To 1999
            PGM(i) = ""
        Next i
        Exit Sub
    End If
    
    If MATCH("QUIT") Or MATCH("SYSTEM") Then  'Or MATCH("EXIT")
        QUIT    'Closes the consol window then ends.
    End If
    
    If MATCH("LIST") Then
        Call LISTSTMT
        GoTo AGAIN
    End If
'    If MATCH("RUN") Then
'        Call CLEARVARS
'        Call INITGETSYM(1)
'        GoTo AGAIN
'    End If
	If MATCH("RUN") Then
    Call CLEARVARS
    ' rebuild function table
    FuncCount = 0
    Call PREPROCESSPROGRAM
    If ERRORS <> 0 Then
        Exit Sub
    End If
    Call INITGETSYM(1)
    GoTo AGAIN
	End If
    
    If MATCH("LOCATE") Then
        Call LOCATESTMT
        GoTo AGAIN
    End If
    
    If MATCH("GOTO") Then Call GOTOSTMT: GoTo AGAIN
    If MATCH("IF") Then Call IFSTMT: GoTo AGAIN
    If MATCH("INPUT") Then Call INPUTSTMT: GoTo AGAIN
    If MATCH("PRINT") Then Call PRINTSTMT: GoTo AGAIN
    If MATCH("REM") Then Call SKIPTOEOL: GoTo AGAIN         'REM has a bug I will need to address later.
    'I want to add this...
    If MATCH("DIM") Then Call DIMSTMT: GoTo AGAIN

    If MATCH("GOSUB") Then Call GOSUBSTMT: GoTo AGAIN
    If MATCH("RETURN") Then Call RETURNSTMT: GoTo AGAIN

    If MATCH("FOR") Then Call FORSTMT: GoTo AGAIN
    If MATCH("NEXT") Then Call NEXTSTMT: GoTo AGAIN

    '5/13/2026 - for DEF FN
    If MATCH("DEF") Then
        If MATCH("FN") Then
            Call DEFFNSTMT
            GoTo AGAIN
        End If
    End If

    'or DEF FN at the least.
    'or SUB/FUNCTION
    'LET
    '
    If MATCH("DEBUG") Then
        Call DEBUGPRINTSTMT
        GoTo AGAIN
    End If
    
    If MATCH("TRACE") Then                                  'Currently only sets a variable.
        Call TraceSTMT
        GoTo AGAIN
    End If
    
    If MATCH("EXIT") Then
        If MATCH("FOR") Then
            Call EXITFORSTMT
            GoTo AGAIN
        End If
    
        BPRINT "EXPECTED FOR AFTER EXIT"
        ERRORS = 1
        Exit Sub
    End If
    
    If MATCH("LOAD") Then                                   'Loads a program into memory.
        Call CLEARVARS
        LoadFile
        GoTo AGAIN
        Exit Sub
    End If
    
    If MATCH("CHAIN") Then                                  'UnTested, but this calls the next program without clearing variables
        Call LoadFile                                       'thus the values set can be manipulated by the next program.
        Call INITGETSYM(1)
        GoTo AGAIN
    End If

    If MATCH("SAVE") Then                                   'Saves a program to disk
        Call SaveFile
        GoTo AGAIN
    End If

    If MATCH("HELP") Then                                   'Guess
        Call HELPSTMT
        GoTo AGAIN
    End If

    'Must be a variable...
    If IsAlpha(Left(TOK, 1)) Then
        Call IDSTMT
        GoTo AGAIN
    End If
    
    BPRINT ("UNKNOWN TOKEN " + "(" + TOK + ")" + " AT LINE " + CStr(CURLINE))
    
End Sub

Sub EXPECT(s As String)
    If MATCH(s) <> 0 Then Exit Sub
    ERRORS = 1
    BPRINT ("EXPECTING " + s + " BUT FOUND " + TOK)
End Sub

Function EXPRESSION%()
    Dim n
    n = ADDEXPR%
EXPRL:
    If TOK = "=" Then
        Call GETSYM
        n = n = ADDEXPR%
        GoTo EXPRL
    End If
    If TOK = "<" Then
        Call GETSYM
        n = n < ADDEXPR%
        GoTo EXPRL
    End If
    If TOK = ">" Then
        Call GETSYM
        n = n > ADDEXPR%
        GoTo EXPRL
    End If
    If TOK = "<>" Then
        Call GETSYM
        n = n <> ADDEXPR%
        GoTo EXPRL
    End If
    If TOK = "<=" Then
        Call GETSYM
        n = n <= ADDEXPR%
        GoTo EXPRL
    End If
    If TOK = ">=" Then
        Call GETSYM
        n = n >= ADDEXPR%
        GoTo EXPRL
    End If
    EXPRESSION% = n
End Function

'5/14/2026
' ------------------------------------------------------------
' FACTOR%
' Numeric expression parser with:
' - arrays
' - LEN()
' - user defined functions
' ------------------------------------------------------------
Function FACTOR%()

    Dim varIndex As Integer
    Dim isString As Boolean
    Dim varValue As Variant

    Dim varName As String
    Dim arrayIndex As Integer

    Dim fnIndex As Integer

    If MATCH("-") Then
        FACTOR% = -TERM%
        Exit Function
    End If

    If MATCH("(") Then
        FACTOR% = EXPRESSION()
        Call EXPECT(")")
        Exit Function
    End If

    If IsDigit(Left(TOK, 1)) Then
        FACTOR% = NUM
        Call GETSYM
        Exit Function
    End If

    ' ----------------------------------------
    ' LEN()
    ' ----------------------------------------
    If UCase$(TOK) = "LEN" Then

        Call GETSYM
        Call EXPECT("(")

        FACTOR% = Len(STRINGEXPR())

        Call EXPECT(")")

        Exit Function

    End If

    ' ----------------------------------------
    ' User Functions
    ' ----------------------------------------
    If IsAlpha(Left(TOK, 1)) Then

        fnIndex = FindFunction(TOK)

        If fnIndex >= 0 Then

            If Functions(fnIndex).ReturnType <> 0 Then

                BPRINT "STRING FUNCTION CANNOT BE USED IN NUMERIC EXPRESSIONS"
                ERRORS = 1
                Exit Function

            End If

            FACTOR% = CALLINTFUNCTION(fnIndex)

            Exit Function

        End If

    End If

    ' ----------------------------------------
    ' Variables / Arrays
    ' ----------------------------------------
    If IsAlpha(Left(TOK, 1)) Then

        varName = TOK

        varIndex = FindVariable(varName)

        ' ----------------------------------------
        ' Declared variable
        ' ----------------------------------------
        If varIndex >= 0 Then

            Call GETSYM

            ' ----------------------------------------
            ' Array access
            ' ----------------------------------------
            If Variables(varIndex).isArray Then

                If MATCH("(") = 0 Then

                    BPRINT "ARRAY INDEX EXPECTED"
                    ERRORS = 1
                    Exit Function

                End If

                arrayIndex = EXPRESSION()

                Call EXPECT(")")

                If ERRORS <> 0 Then Exit Function

                If arrayIndex < 0 Or _
                   arrayIndex > Variables(varIndex).arraySize Then

                    BPRINT "ARRAY INDEX OUT OF RANGE"
                    ERRORS = 1
                    Exit Function

                End If

                ' Integer arrays only here
                If Variables(varIndex).varType <> 0 Then

                    BPRINT "STRING ARRAY CANNOT BE USED IN NUMERIC EXPRESSIONS"
                    ERRORS = 1
                    Exit Function

                End If

                FACTOR% = Variables(varIndex).IntArray(arrayIndex)

                Exit Function

            End If

            ' ----------------------------------------
            ' Scalar variable
            ' ----------------------------------------
            If Variables(varIndex).varType = 1 Then

                BPRINT "STRING VARIABLE " + varName + _
                       " CANNOT BE USED IN NUMERIC EXPRESSIONS"

                ERRORS = 1
                Exit Function

            End If

            FACTOR% = Variables(varIndex).IntValue

            Exit Function

        End If

        ' ----------------------------------------
        ' Legacy A-Z variables
        ' ----------------------------------------
        If Len(varName) = 1 Then

            If varName >= "A" And varName <= "Z" Then

                FACTOR% = VARS(Asc(varName) - Asc("A"))

                Call GETSYM

                Exit Function

            End If

        End If

    End If

    BPRINT ("UNEXPECTED SYM " + TOK + " IN FACTOR")
    ERRORS = 1

End Function

'5/13/2026 - for DEF FN
Sub DEFFNSTMT()

    Dim fname As String
    Dim idx As Integer
    Dim p As Integer

    fname = TOK
    Call GETSYM

    idx = FuncCount
    FuncCount = FuncCount + 1

    Functions(idx).Name = fname
    Functions(idx).IsDefined = True

    Call EXPECT("(")

    ' ---- parse params ----
    Do While TOK <> ")"

        Functions(idx).Params(Functions(idx).ParamCount).Name = TOK
        Call GETSYM

        Call EXPECT("AS")

        If UCase$(TOK) = "STRING" Then
            Functions(idx).Params(Functions(idx).ParamCount).paramType = 1
        Else
            Functions(idx).Params(Functions(idx).ParamCount).paramType = 0
        End If

        Call GETSYM
        Functions(idx).ParamCount = Functions(idx).ParamCount + 1

        If TOK <> ")" Then Call EXPECT(",")
    Loop

    Call EXPECT(")")

    Call EXPECT("AS")

    If UCase$(TOK) = "STRING" Then
        Functions(idx).ReturnType = 1
    Else
        Functions(idx).ReturnType = 0
    End If

    Call GETSYM

    ' ---- capture function body start ----
    Functions(idx).StartLine = CURLINE + 1

    ' skip lines until END FN
    Dim scan As Integer
    scan = CURLINE

    Do While scan <= 1999
        Call INITGETSYM(scan)

        If MATCH("END") Then
            If MATCH("FN") Then
                Functions(idx).EndLine = scan
                Exit Do
            End If
        End If

        scan = scan + 1
    Loop

End Sub
'5/9/2026
'Intrinsic String Expression Parser
Function STRINGEXPR() As String

    Dim s As String

    s = STRINGFACTOR()

    Do While TOK = "+"

        Call GETSYM

        s = s & STRINGFACTOR()

    Loop

    STRINGEXPR = s

End Function

'5/14/2026
' ------------------------------------------------------------
' STRINGFACTOR
' String parser with:
' - arrays
' - MID/CHR
' - user defined functions
' ------------------------------------------------------------
Function STRINGFACTOR() As String

    Dim s As String
    Dim startPos As Integer
    Dim lengthVal As Integer
    Dim n As Integer

    Dim varIndex As Integer
    Dim varName As String
    Dim arrayIndex As Integer

    Dim fnIndex As Integer

    ' ----------------------------------------
    ' String literal
    ' ----------------------------------------
    If TOKTYPE = TOK_STRING Then

        STRINGFACTOR = TOK
        Call GETSYM
        Exit Function

    End If

    ' ----------------------------------------
    ' User Functions
    ' ----------------------------------------
    If IsAlpha(Left(TOK, 1)) Then

        fnIndex = FindFunction(TOK)

        If fnIndex >= 0 Then

            If Functions(fnIndex).ReturnType <> 1 Then

                BPRINT "INTEGER FUNCTION CANNOT BE USED IN STRING EXPRESSIONS"
                ERRORS = 1
                Exit Function

            End If

            STRINGFACTOR = CALLSTRINGFUNCTION(fnIndex)

            Exit Function

        End If

    End If

    ' ----------------------------------------
    ' String variable / array
    ' ----------------------------------------
    If IsAlpha(Left(TOK, 1)) Then

        varName = TOK

        varIndex = FindVariable(varName)

        If varIndex >= 0 Then

            Call GETSYM

            ' ----------------------------------------
            ' Array access
            ' ----------------------------------------
            If Variables(varIndex).isArray Then

                If MATCH("(") = 0 Then

                    BPRINT "ARRAY INDEX EXPECTED"
                    ERRORS = 1
                    Exit Function

                End If

                arrayIndex = EXPRESSION()

                Call EXPECT(")")

                If ERRORS <> 0 Then Exit Function

                If arrayIndex < 0 Or _
                   arrayIndex > Variables(varIndex).arraySize Then

                    BPRINT "ARRAY INDEX OUT OF RANGE"
                    ERRORS = 1
                    Exit Function

                End If

                If Variables(varIndex).varType <> 1 Then

                    BPRINT "INTEGER ARRAY CANNOT BE USED IN STRING EXPRESSIONS"
                    ERRORS = 1
                    Exit Function

                End If

                STRINGFACTOR = Variables(varIndex).StrArray(arrayIndex)

                Exit Function

            End If

            ' ----------------------------------------
            ' Scalar string variable
            ' ----------------------------------------
            If Variables(varIndex).varType = 1 Then

                STRINGFACTOR = Variables(varIndex).strValue
                Exit Function

            End If

        End If

    End If

    ' ----------------------------------------
    ' MID()
    ' ----------------------------------------
    If UCase$(TOK) = "MID" Or UCase$(TOK) = "MID$" Then

        Call GETSYM
        Call EXPECT("(")

        s = STRINGEXPR()

        Call EXPECT(",")

        startPos = EXPRESSION()

        If MATCH(",") Then
            lengthVal = EXPRESSION()
        Else
            lengthVal = Len(s)
        End If

        Call EXPECT(")")

        STRINGFACTOR = Mid$(s, startPos, lengthVal)

        Exit Function

    End If

    ' ----------------------------------------
    ' CHR()
    ' ----------------------------------------
    If UCase$(TOK) = "CHR" Or UCase$(TOK) = "CHR$" Then

        Call GETSYM
        Call EXPECT("(")

        n = EXPRESSION()

        Call EXPECT(")")

        STRINGFACTOR = Chr$(n)

        Exit Function

    End If

    BPRINT "EXPECTED STRING VALUE"
    ERRORS = 1

End Function

'5/14/2026
' ------------------------------------------------------------
' CALLINTFUNCTION
' ------------------------------------------------------------
Function CALLINTFUNCTION(ByVal fnIndex As Integer) As Integer

    Dim argInt(10) As Integer
    Dim argStr(10) As String

    Dim i As Integer
    Dim saveLine As Integer
    Dim saveTextPos As Integer
    Dim saveTok As String
    Dim saveTokType As Integer

    Dim paramName As String
    Dim paramType As Integer
    Dim paramVarIndex As Integer

    'just test code here
    'BPRINT "INT FUNCTION CALL: " & Functions(fnIndex).Name

    ' ----------------------------------------
    ' Save execution state
    ' ----------------------------------------
    saveLine = CURLINE
    saveTextPos = TEXTP
    saveTok = TOK
    saveTokType = TOKTYPE

    ' ----------------------------------------
    ' Function name
    ' ----------------------------------------
    Call GETSYM

    Call EXPECT("(")

    ' ----------------------------------------
    ' Parse arguments
    ' ----------------------------------------
    For i = 0 To Functions(fnIndex).ParamCount - 1

        paramType = Functions(fnIndex).Params(i).paramType

        If paramType = 1 Then
            argStr(i) = STRINGEXPR()
        Else
            argInt(i) = EXPRESSION()
        End If

        If i < Functions(fnIndex).ParamCount - 1 Then
            Call EXPECT(",")
        End If

    Next i

    Call EXPECT(")")

    ' ----------------------------------------
    ' Create local variables
    ' ----------------------------------------
    For i = 0 To Functions(fnIndex).ParamCount - 1

        paramName = Functions(fnIndex).Params(i).Name
        paramType = Functions(fnIndex).Params(i).paramType

        Call DeclareVariable(paramName, paramType)

        paramVarIndex = FindVariable(paramName)

        If paramType = 1 Then
            Variables(paramVarIndex).strValue = argStr(i)
        Else
            Variables(paramVarIndex).IntValue = argInt(i)
        End If

    Next i

    ' ----------------------------------------
    ' Create return variable
    ' function name itself
    ' ----------------------------------------
    Call DeclareVariable(Functions(fnIndex).Name, 0)

    ' ----------------------------------------
    ' Execute function body
    ' ----------------------------------------
    Call INITGETSYM(Functions(fnIndex).StartLine)

    Do While CURLINE <= Functions(fnIndex).EndLine

        If TOK = "" Then
            Call INITGETSYM(CURLINE + 1)
        Else

            If MATCH("RETURN") Then
                Exit Do
            End If

            If MATCH("END") Then
                If MATCH("FN") Then
                    Exit Do
                End If
            End If

            DOCMD

        End If

        If ERRORS <> 0 Then Exit Do

    Loop

    ' ----------------------------------------
    ' Get return value
    ' ----------------------------------------
    paramVarIndex = FindVariable(Functions(fnIndex).Name)

    If paramVarIndex >= 0 Then
        FunctionReturnInt = Variables(paramVarIndex).IntValue
    Else
        FunctionReturnInt = 0
    End If

    ' ----------------------------------------
    ' Restore execution state
    ' ----------------------------------------
    CURLINE = saveLine
    TEXTP = saveTextPos
    TOK = saveTok
    TOKTYPE = saveTokType
    THELIN = PGM(CURLINE)

    CALLINTFUNCTION = FunctionReturnInt

End Function


'5/14/2026
' ------------------------------------------------------------
' CALLSTRINGFUNCTION
' ------------------------------------------------------------
Function CALLSTRINGFUNCTION(ByVal fnIndex As Integer) As String

    Dim argInt(10) As Integer
    Dim argStr(10) As String

    Dim i As Integer
    Dim saveLine As Integer
    Dim saveTextPos As Integer
    Dim saveTok As String
    Dim saveTokType As Integer

    Dim paramName As String
    Dim paramType As Integer
    Dim paramVarIndex As Integer

    'just test code here
    'BPRINT "STRING FUNCTION CALL: " & Functions(fnIndex).Name

    ' ----------------------------------------
    ' Save execution state
    ' ----------------------------------------
    saveLine = CURLINE
    saveTextPos = TEXTP
    saveTok = TOK
    saveTokType = TOKTYPE

    ' ----------------------------------------
    ' Function name
    ' ----------------------------------------
    Call GETSYM

    Call EXPECT("(")

    ' ----------------------------------------
    ' Parse arguments
    ' ----------------------------------------
    For i = 0 To Functions(fnIndex).ParamCount - 1

        paramType = Functions(fnIndex).Params(i).paramType

        If paramType = 1 Then
            argStr(i) = STRINGEXPR()
        Else
            argInt(i) = EXPRESSION()
        End If

        If i < Functions(fnIndex).ParamCount - 1 Then
            Call EXPECT(",")
        End If

    Next i

    Call EXPECT(")")

    ' ----------------------------------------
    ' Create local variables
    ' ----------------------------------------
    For i = 0 To Functions(fnIndex).ParamCount - 1

        paramName = Functions(fnIndex).Params(i).Name
        paramType = Functions(fnIndex).Params(i).paramType

        Call DeclareVariable(paramName, paramType)

        paramVarIndex = FindVariable(paramName)

        If paramType = 1 Then
            Variables(paramVarIndex).strValue = argStr(i)
        Else
            Variables(paramVarIndex).IntValue = argInt(i)
        End If

    Next i

    ' ----------------------------------------
    ' Create return variable
    ' function name itself
    ' ----------------------------------------
    Call DeclareVariable(Functions(fnIndex).Name, 1)

    ' ----------------------------------------
    ' Execute function body
    ' ----------------------------------------
    Call INITGETSYM(Functions(fnIndex).StartLine)

    Do While CURLINE <= Functions(fnIndex).EndLine

        If TOK = "" Then
            Call INITGETSYM(CURLINE + 1)
        Else

            If MATCH("RETURN") Then
                Exit Do
            End If

            If MATCH("END") Then
                If MATCH("FN") Then
                    Exit Do
                End If
            End If

            DOCMD

        End If

        If ERRORS <> 0 Then Exit Do

    Loop

    ' ----------------------------------------
    ' Get return value
    ' ----------------------------------------
    paramVarIndex = FindVariable(Functions(fnIndex).Name)

    If paramVarIndex >= 0 Then
        FunctionReturnString = Variables(paramVarIndex).strValue
    Else
        FunctionReturnString = ""
    End If

    ' ----------------------------------------
    ' Restore execution state
    ' ----------------------------------------
    CURLINE = saveLine
    TEXTP = saveTextPos
    TOK = saveTok
    TOKTYPE = saveTokType
    THELIN = PGM(CURLINE)

    CALLSTRINGFUNCTION = FunctionReturnString

End Function


Sub GETCH()
    If TEXTP > Len(THELIN) Then
        ch = ""
        Exit Sub
    End If
    ch = Mid$(THELIN, TEXTP, 1)
    TEXTP = TEXTP + 1
End Sub

Sub GETSYM()
    TOK = ""
    While ch <= " "
        If ch = "" Then
            Exit Sub
        End If
        Call GETCH
    Wend


    TOK = ch
    If InStr(",;=+-*/()", ch) > 0 Then Call GETCH: Exit Sub
    If ch = "<" Then
        Call GETCH
        If ch = "=" Or ch = ">" Then
            TOK = TOK + ch
            Call GETCH
        End If
        Exit Sub
    End If
    If ch = ">" Then
        Call GETCH
        If ch = "=" Then TOK = TOK + ch: Call GETCH
        Exit Sub
    End If
    If ch = DQ Then
        Call READSTR
        Exit Sub
    End If
    If IsAlpha(ch) Then
        Call READIDENT
        Exit Sub
    End If
    If IsDigit(ch) Then
        Call READINT
        Exit Sub
    End If
    
    BPRINT ("WHAT->" + ch)
    ERRORS = 1
End Sub

Private Function IsAlpha(ByVal ch As String) As Boolean
    IsAlpha = (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z")
End Function

Private Function IsDigit(ByVal ch As String) As Boolean
    IsDigit = (ch >= "0" And ch <= "9")
End Function

Private Function IsAlphaNumeric(ByVal ch As String) As Boolean
    IsAlphaNumeric = IsAlpha(ch) Or IsDigit(ch)
End Function

'5/8/2026 - New...  replaces If ch >= "A" And ch <= "Z" Then interactions everywhere.
Private Function IsIdentChar(ByVal ch As String, ByVal isFirst As Boolean) As Boolean

    If isFirst Then
        IsIdentChar = IsAlpha(ch)
        Exit Function
    End If

    IsIdentChar = IsAlphaNumeric(ch) Or (ch = "_")

End Function

Function GETVARINDEX%()
    If Left$(TOK, 1) < "A" Or Left$(TOK, 1) > "Z" Then
        BPRINT ("NOT A VARIABLE")  '+ Chr(13)
        ERRORS = 1
        Exit Function
    End If
    GETVARINDEX% = Asc(Left$(TOK, 1)) - Asc("A")
    Dbg CStr(CURLINE), "Function GETVARINDEX%()", CStr(Asc(Left$(TOK, 1)) - Asc("A"))
    Call GETSYM
End Function

Sub GOTOLINE()
    Call VALIDLINENUM
    Call INITGETSYM(NUM)
End Sub

Sub GOTOSTMT()
    If IsDigit(Left(TOK, 1)) Then
        Call GOTOLINE
        Exit Sub
    End If
    BPRINT ("LINE NUMBER MUST FOLLOW GOTO")
    ERRORS = 1
End Sub

Sub TraceSTMT()
    Dbg "TraceSTMT()", TOK, "EXPECTING ON/OFF OR Nothing"
    
    If TOK = "ON" Then
        DEBUGTRACE = QTRUE
        
    ElseIf TOK = "OFF" Then
        DEBUGTRACE = QFALSE
        
    ElseIf TOK = "" Then   'Just getting trace status
        If DEBUGTRACE = QTRUE Then
            BPRINT ("TRACE IS ON")
        Else
            BPRINT ("TRACE IS OFF")
        End If
    Else
        BPRINT ("WTF IS " + TOK)
    End If
    GETSYM
End Sub

' ------------------------------------------------------------
' DIM Statement Parsing Function
' ------------------------------------------------------------
'5/13/2026 - DIMSTMT altered for Arrays
Sub DIMSTMT()

    Dim varName As String
    Dim varType As Integer      ' 0 = integer, 1 = string

    Dim isArray As Integer
    Dim arraySize As Integer

    ' -------------------------------------------------
    ' Parse variable name
    ' -------------------------------------------------
    varName = TOK

    Call GETSYM

    ' -------------------------------------------------
    ' Optional array declaration
    ' DIM myArray(10) AS INTEGER
    ' -------------------------------------------------
    If MATCH("(") Then

        isArray = 1

        arraySize = EXPRESSION()

        Call EXPECT(")")

        If ERRORS <> 0 Then Exit Sub

        If arraySize < 0 Then
            BPRINT "ARRAY SIZE MUST BE ZERO OR GREATER"
            ERRORS = 1
            Exit Sub
        End If

    Else

        isArray = 0
        arraySize = 0

    End If

    ' -------------------------------------------------
    ' Expect AS keyword
    ' -------------------------------------------------
    If MATCH("AS") Then
        'we continue... life is good.
    Else
        BPRINT "EXPECTED 'AS' KEYWORD AFTER VARIABLE NAME"
        ERRORS = 1
        Exit Sub
    End If

    ' -------------------------------------------------
    ' Get variable type
    ' -------------------------------------------------
    If UCase(TOK) = "INTEGER" Then

        varType = 0

    ElseIf UCase(TOK) = "STRING" Then

        varType = 1

    Else

        BPRINT "EXPECTED 'INTEGER' OR 'STRING' AFTER 'AS' KEYWORD"
        ERRORS = 1
        Exit Sub

    End If

    ' -------------------------------------------------
    ' Declare variable / array
    ' -------------------------------------------------
    Call DeclareVariable(varName, varType, isArray, arraySize)

    ' -------------------------------------------------
    ' Move to next token
    ' -------------------------------------------------
    Call GETSYM

End Sub

'5/13/2026
Sub IDSTMT()

    Dim varName As String
    Dim varIndex As Integer

    Dim isArrayAccess As Integer
    Dim arrayIndex As Integer

    varName = TOK

    Call GETSYM

    ' -------------------------------------------------
    ' Array assignment
    ' Example:
    ' myArray(5)=123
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

    varIndex = FindVariable(varName)

    ' -------------------------------------------------
    ' Declared variable
    ' -------------------------------------------------
    If varIndex >= 0 Then

        ' -------------------------------------------------
        ' ARRAY VARIABLE
        ' -------------------------------------------------
        If Variables(varIndex).isArray Then

            If isArrayAccess = 0 Then

                BPRINT "ARRAY INDEX EXPECTED"
                ERRORS = 1
                Exit Sub

            End If

            ' Bounds check
            If arrayIndex < 0 Or _
               arrayIndex > Variables(varIndex).arraySize Then

                BPRINT "ARRAY INDEX OUT OF RANGE"
                ERRORS = 1
                Exit Sub

            End If

            ' ---------------------------------------------
            ' STRING ARRAY
            ' ---------------------------------------------
            If Variables(varIndex).varType = 1 Then

                Variables(varIndex).StrArray(arrayIndex) = STRINGEXPR()

                Exit Sub

            End If

            ' ---------------------------------------------
            ' INTEGER ARRAY
            ' ---------------------------------------------
            Variables(varIndex).IntArray(arrayIndex) = EXPRESSION()

            Exit Sub

        End If

        ' -------------------------------------------------
        ' NON-ARRAY VARIABLE
        ' -------------------------------------------------
        If isArrayAccess <> 0 Then

            BPRINT "VARIABLE IS NOT AN ARRAY"
            ERRORS = 1
            Exit Sub

        End If

        ' -------------------------------------------------
        ' STRING variable
        ' -------------------------------------------------
        If Variables(varIndex).varType = 1 Then

            Variables(varIndex).strValue = STRINGEXPR()

            Exit Sub

        End If

        ' -------------------------------------------------
        ' INTEGER variable
        ' -------------------------------------------------
        Variables(varIndex).IntValue = EXPRESSION()

        Exit Sub

    End If

    ' -------------------------------------------------
    ' Legacy A-Z variable support
    ' -------------------------------------------------
    If Len(varName) = 1 Then

        If varName >= "A" And varName <= "Z" Then

            If isArrayAccess <> 0 Then

                BPRINT "LEGACY VARIABLES DO NOT SUPPORT ARRAYS"
                ERRORS = 1
                Exit Sub

            End If

            VARS(Asc(varName) - Asc("A")) = EXPRESSION()

            Exit Sub

        End If

    End If

    BPRINT "UNKNOWN VARIABLE " & varName
    ERRORS = 1

End Sub

Sub GOSUBSTMT()

    If GOSUBSP >= 100 Then
        BPRINT "GOSUB STACK OVERFLOW"
        ERRORS = 1
        Exit Sub
    End If

    If Not IsDigit(Left$(TOK, 1)) Then
        BPRINT "LINE NUMBER MUST FOLLOW GOSUB"
        ERRORS = 1
        Exit Sub
    End If

    GOSUBSP = GOSUBSP + 1

    ' save next executable line
    GOSUBSTACK(GOSUBSP) = CURLINE + 1

    Call GOTOLINE

End Sub

Sub RETURNSTMT()

    If GOSUBSP <= 0 Then
        BPRINT "RETURN WITHOUT GOSUB"
        ERRORS = 1
        Exit Sub
    End If

    Call INITGETSYM(GOSUBSTACK(GOSUBSP))

    GOSUBSP = GOSUBSP - 1

End Sub

' ------------------------------------------------------------
' Initialize the new variable system
' ------------------------------------------------------------
Sub InitVariableSystem()
    ' Initialize variable count
    VarCount = 0

    ' Clear the variable table
    Dim i As Integer
    For i = 0 To 100
        Variables(i).Name = ""
        Variables(i).varType = 0
        Variables(i).IntValue = 0
        Variables(i).strValue = ""
        Variables(i).IsDeclared = False
    Next i
End Sub

Sub IFSTMT()
    Dim B As Integer
    If EXPRESSION = 0 Then Call SKIPTOEOL: Exit Sub
    B = MATCH("THEN")
    If IsDigit(Left(TOK, 1)) Then 'Usage: IF A=A THEN 100
        Call GOTOLINE
    Else    'Added March 26, 2018
        'Usage: IF A=A THEN <CMD> <ARGS>
        'Chris... this little experiment works, however you cannot use the END statement as
        'we are actually calling DOCMD from within DOCMD. END doesn't cause an error, it just does nothing.
        DOCMD
    End If
End Sub

Sub INITGETSYM(n As Integer)
    CURLINE = n
    TEXTP = 1
    THELIN = PGM(CURLINE)
    ch = " "
    Call GETSYM
End Sub

'5/13/2026 - Altered for arrays
Sub INPUTSTMT()

    Dim VAR As Integer
    Dim varName As String
    Dim isString As Boolean

    Dim varIndex As Integer
    Dim Z As String

    Dim isArray As Integer
    Dim arrayIndex As Integer

    ' -------------------------------------------------
    ' Prompt handling (unchanged)
    ' -------------------------------------------------
    If TOKTYPE = TOK_STRING Then

        BPRINT TOK & ";"
        Call GETSYM
        Call EXPECT(",")

    Else

        BPRINT "? ;"

    End If

    ' -------------------------------------------------
    ' Get variable name
    ' -------------------------------------------------
    varName = TOK
    Call GETSYM

    ' -------------------------------------------------
    ' Array detection: varName(index)
    ' -------------------------------------------------
    isArray = 0
    arrayIndex = 0

    If TOK = "(" Then

        isArray = 1
        Call GETSYM

        arrayIndex = EXPRESSION()

        Call EXPECT(")")

    End If

    ' -------------------------------------------------
    ' Input value
    ' -------------------------------------------------
    LINE_INPUT "", Z

    ' -------------------------------------------------
    ' Named variable OR A-Z variable
    ' -------------------------------------------------
    If Len(varName) > 1 Or (varName >= "A" And varName <= "Z") Then

        varIndex = FindVariable(varName)

        If varIndex >= 0 Then

            ' -------------------------------------------------
            ' Declared variable
            ' -------------------------------------------------
            If Variables(varIndex).isArray Then

                ' ARRAY ASSIGNMENT
                If isArray = 0 Then

                    BPRINT "ARRAY INDEX EXPECTED"
                    ERRORS = 1
                    Exit Sub

                End If

                If arrayIndex < 0 Or arrayIndex > Variables(varIndex).arraySize Then

                    BPRINT "ARRAY INDEX OUT OF RANGE"
                    ERRORS = 1
                    Exit Sub

                End If

                If Variables(varIndex).varType = 1 Then
                    Variables(varIndex).StrArray(arrayIndex) = Z
                Else
                    Variables(varIndex).IntArray(arrayIndex) = CInt(Z)
                End If

            Else

                ' SCALAR VARIABLE
                If isArray <> 0 Then

                    BPRINT "VARIABLE IS NOT AN ARRAY"
                    ERRORS = 1
                    Exit Sub

                End If

                If Variables(varIndex).varType = 1 Then
                    Variables(varIndex).strValue = Z
                Else
                    Variables(varIndex).IntValue = CInt(Z)
                End If

            End If

            Exit Sub

        End If

        ' -------------------------------------------------
        ' Legacy A-Z variables
        ' -------------------------------------------------
        If isArray <> 0 Then
            BPRINT "LEGACY VARIABLES DO NOT SUPPORT ARRAYS"
            ERRORS = 1
            Exit Sub
        End If

        VAR = GETVARINDEX
        VARS(VAR) = CInt(Z)

        Exit Sub

    End If

    ' -------------------------------------------------
    ' Default A-Z fallback (single-letter only)
    ' -------------------------------------------------
    If isArray <> 0 Then
        BPRINT "LEGACY VARIABLES DO NOT SUPPORT ARRAYS"
        ERRORS = 1
        Exit Sub
    End If

    VAR = GETVARINDEX
    VARS(VAR) = CInt(Z)

End Sub

Sub LISTSTMT()
    Dim i As Integer
    For i = 1 To 1999
        If PGM(i) <> "" Then
            BPRINT (CStr(i) + " " + PGM(i))
        End If
    Next i
    'Print
    BPRINT ("")
End Sub

'5/13/2026 - For Statement added just after arrays
Sub FORSTMT()

    Dim varName As String
    Dim varIndex As Integer
    Dim startVal As Integer
    Dim endVal As Integer
    Dim stepVal As Integer

    ' -----------------------------------------
    ' Get loop variable
    ' -----------------------------------------
    varName = TOK
    Call GETSYM

    Call EXPECT("=")
    
    startVal = EXPRESSION()
    
    Call EXPECT("TO")
    
    endVal = EXPRESSION()

    ' -----------------------------------------
    ' STEP (optional)
    ' -----------------------------------------
    stepVal = 1

    If UCase$(TOK) = "STEP" Then
        Call GETSYM
        stepVal = EXPRESSION()
    End If

    varIndex = FindVariable(varName)

    If varIndex < 0 Then
        BPRINT "UNDECLARED VARIABLE IN FOR LOOP"
        ERRORS = 1
        Exit Sub
    End If

    If FORSP >= 100 Then
        BPRINT "FOR STACK OVERFLOW"
        ERRORS = 1
        Exit Sub
    End If

    ' -----------------------------------------
    ' Initialize loop variable
    ' -----------------------------------------
    Variables(varIndex).IntValue = startVal

    ' -----------------------------------------
    ' Push loop state
    ' -----------------------------------------
    FORSP = FORSP + 1

    FORVAR(FORSP) = varName
    FORLIMIT(FORSP) = endVal
    FORSTEP(FORSP) = stepVal

    ' CRITICAL FIX:
    ' store the line of FOR so NEXT can reliably return to FOR+1 execution point
    FORSTACK(FORSP) = CURLINE

End Sub

'5/13/2026 - Added
Sub NEXTSTMT()

    Dim varName As String
    Dim varIndex As Integer
    Dim StartLine As Integer

    varName = TOK
    Call GETSYM

    varIndex = FindVariable(varName)

    If varIndex < 0 Then
        BPRINT "NEXT WITHOUT FOR VARIABLE"
        ERRORS = 1
        Exit Sub
    End If

    If FORSP <= 0 Then
        BPRINT "FOR STACK UNDERFLOW"
        ERRORS = 1
        Exit Sub
    End If

    ' -----------------------------------------
    ' Validate matching FOR/NEXT pair
    ' -----------------------------------------
    If FORVAR(FORSP) <> varName Then
        BPRINT "NEXT DOES NOT MATCH CURRENT FOR"
        ERRORS = 1
        Exit Sub
    End If

    ' -----------------------------------------
    ' Apply STEP increment (CRITICAL FIX)
    ' -----------------------------------------
    Variables(varIndex).IntValue = Variables(varIndex).IntValue + FORSTEP(FORSP)

    ' -----------------------------------------
    ' Check loop limit (STEP-aware logic)
    ' -----------------------------------------
    If (FORSTEP(FORSP) > 0 And Variables(varIndex).IntValue <= FORLIMIT(FORSP)) Or _
       (FORSTEP(FORSP) < 0 And Variables(varIndex).IntValue >= FORLIMIT(FORSP)) Then

        ' CRITICAL FIX:
        ' resume execution AFTER FOR line
        StartLine = FORSTACK(FORSP)

        Call INITGETSYM(StartLine + 1)

        Exit Sub

    End If

    ' -----------------------------------------
    ' Loop finished ? pop stack
    ' -----------------------------------------
    FORSP = FORSP - 1

End Sub

'5/13/2026
Sub EXITFORSTMT()

    Dim depth As Integer
    Dim saveLine As Integer

    If FORSP <= 0 Then
        BPRINT "EXIT FOR WITHOUT ACTIVE FOR"
        ERRORS = 1
        Exit Sub
    End If

    depth = 0
    saveLine = CURLINE

SCANNEXT:

    saveLine = saveLine + 1

    If saveLine > 1999 Then
        BPRINT "EXIT FOR COULD NOT FIND MATCHING NEXT"
        ERRORS = 1
        Exit Sub
    End If

    If PGM(saveLine) = "" Then
        GoTo SCANNEXT
    End If

    Call INITGETSYM(saveLine)

    If MATCH("FOR") Then
        depth = depth + 1
        GoTo SCANNEXT
    End If

    If MATCH("NEXT") Then

        If depth = 0 Then

            ' pop current FOR stack
            FORSP = FORSP - 1

            ' continue AFTER NEXT
            Call INITGETSYM(saveLine + 1)

            Exit Sub

        End If

        depth = depth - 1

    End If

    GoTo SCANNEXT

End Sub

Sub LOCATESTMT()
    Dim y As Integer, x As Integer, B As Integer
    'Can be an expression, number, or variable.
    'Simple version: No error checking.  Only accepts expression which can be... 7,7 or 6+1,7

    y = EXPRESSION
    If MATCH(",") = 0 Then
    'no second arg
    Locate y
    Else
    x = EXPRESSION
    Locate y, x
    End If
 
 End Sub
 
'5/13/2026 - New PRINTSTMT for arrays
Sub PRINTSTMT()

    Dim PRINTNL As Integer

    PRINTNL = 1

    Do While TOK <> ""

        PRINTNL = 1

        ' -------------------------------------------------
        ' String expressions
        ' -------------------------------------------------
        If TOKTYPE = TOK_STRING Or _
           UCase$(TOK) = "MID" Or _
           UCase$(TOK) = "CHR" Then

            BPRINT STRINGEXPR() & ";"

        ' -------------------------------------------------
        ' Declared STRING variables / arrays
        ' -------------------------------------------------
        ElseIf FindVariable(TOK) >= 0 Then

            Dim varIndex As Integer

            varIndex = FindVariable(TOK)

            If Variables(varIndex).varType = 1 Then

                BPRINT STRINGEXPR() & ";"

            Else

                BPRINT CStr(EXPRESSION()) & ";"

            End If

        ' -------------------------------------------------
        ' Numeric expressions
        ' -------------------------------------------------
        Else

            BPRINT CStr(EXPRESSION()) & ";"

        End If

        ' -------------------------------------------------
        ' Handle separators
        ' -------------------------------------------------
        If MATCH(",") = 0 And MATCH(";") = 0 Then
            Exit Do
        End If

        PRINTNL = 0

    Loop

    If PRINTNL <> 0 Then
        BPRINT ""
    End If

End Sub

Sub DEBUGPRINTSTMT()
    Dim PRINTNL As Integer, v As String
    PRINTNL = 1
    Do While TOK <> ""

        PRINTNL = 1

        ' -------------------------------------------------
        ' String literal
        ' -------------------------------------------------
        If TOKTYPE = TOK_STRING Then

            BPRINT TOK & ";"
            Call GETSYM

        ' -------------------------------------------------
        ' Declared variable
        ' -------------------------------------------------
        ElseIf FindVariable(TOK) >= 0 Then
        Dim isString As Boolean

            v = GetVariableValue(TOK, True)

            If TOK_STRING Then
                DebugConsole.Debug_PrintLine CStr(v) '& ";"
            Else
                DebugConsole.Debug_PrintLine CStr(v) '& ";"
            End If

            Call GETSYM

        ' -------------------------------------------------
        ' Numeric expression / legacy vars
        ' -------------------------------------------------
        Else

            DebugConsole.Debug_PrintLine CStr(EXPRESSION) '& ";"

        End If

        ' -------------------------------------------------
        ' Handle separators
        ' -------------------------------------------------
        If MATCH(",") = 0 And MATCH(";") = 0 Then
            Exit Do
        End If

        PRINTNL = 0

    Loop
    If PRINTNL <> 0 Then
        'Print
        UDbg "CR+LF"
    End If
End Sub

'5/9/2026 - Replaced due to a problem with custom Identifiers
Sub READIDENT()
    TOKTYPE = TOK_IDENT

    Dim isFirst As Integer
    isFirst = 1

    TOK = ""

     While IsIdentChar(ch, isFirst)
        TOK = TOK + ch
        Call GETCH
    Wend
End Sub

'5/8/2026
Sub READINT()
    TOKTYPE = TOK_NUMBER
    TOK = ""
    'While ch >= "0" And ch <= "9"
    While IsDigit(ch)
        TOK = TOK + ch
        Call GETCH
    Wend
    NUM = Val(TOK)
End Sub

'5/8/2026 - Here the hope is to eliminate quotes on the read... this will normalize things
'but routines will need to be fixed because they are made for the broken routine.
Sub READSTR()
    TOKTYPE = TOK_STRING
    TOK = ""

    Call GETCH

    While ch <> Chr$(34)

        If ch = "" Then
            BPRINT "STRING NOT TERMINATED"
            ERRORS = 1
            Exit Sub
        End If

        TOK = TOK & ch
        Call GETCH

    Wend

    Call GETCH

End Sub

Sub SKIPTOEOL()
    While ch <> ""
        Call GETCH
    Wend
    Call GETSYM
End Sub

Function TERM%()
    Dim n
    n = FACTOR%
TERML:
    If TOK = "*" Then
        Call GETSYM
        n = n * FACTOR%
        GoTo TERML
    End If
    If TOK = "/" Then
        Call GETSYM
        n = n / FACTOR%
        GoTo TERML
    End If
    TERM% = n
End Function

Sub VALIDLINENUM()
    If NUM > 0 And NUM <= 1999 Then
        Exit Sub
    End If

    BPRINT ("LINE NUMBER OUT OF RANGE")
    ERRORS = 1
End Sub

Sub HELPSTMT()
    BPRINT ("Intrprtr, v1: Built in HELP" + Chr(13))
    BPRINT (Chr(13))
    BPRINT ("Console/Language commands... UPPER CASE IS EXPECTED." + Chr(13))
    BPRINT ("QUIT" + "Closes the interpreter." + Chr(13))
    BPRINT (" TRACE    " + " - " + "ON/OFF Currently only supported in the debugger" + Chr(13))
    BPRINT (Chr(13))
    BPRINT ("Variables:" + "Supports Strings and Integers only DIM SomeVar AS STRING, DIM OtherVar AS INTEGER" + Chr(13))
    BPRINT ("Also Supports:" + "Pre-Defined variables are real numbers. Pre-Declared as A-Z" + Chr(13))
    BPRINT (Chr(13))
    BPRINT (" HELP   " + " - " + "This screen" + Chr(13))
    BPRINT (" DIM   " + " - " + "DIM MyVar AS STRING/DIM OtherVar AS INTEGER" + Chr(13))
    BPRINT (" CHAIN  " + " - " + "Loads and runs a program from disk, Retaining set variables." + Chr(13))
    BPRINT (" IF     " + " - " + "ie: IF A=1 THEN STATEMENT/OR LINENUM" + Chr(13))
    BPRINT (" NEW    " + " - " + "Clears variables and any currently loaded program from memory." + Chr(13))
    BPRINT (" RUN    " + " - " + "Run the program in memory." + Chr(13))
    BPRINT (" LIST   " + " - " + "Prints the current program to screen" + Chr(13))
    BPRINT (" SAVE   " + " - " + "Saves program to disk" + Chr(13))
    BPRINT (" LOAD   " + " - " + "Loads a program from disk" + Chr(13))
    BPRINT (" REM    " + " - " + "Remark" + Chr(13))
    BPRINT (" GOTO   " + " - " + "Transfers control to a specified line number." + Chr(13))
    BPRINT (" PRINT  " + " - " + "Prints output to the screen." + Chr(13))
    BPRINT (" INPUT  " + " - " + "Inputs a value" + Chr(13))
    BPRINT (" LOCATE  " + " - " + "Places the cursor on a specific row and column on the screen." + Chr(13))
    BPRINT (" END    " + " - " + "Ends the running program" + Chr(13))
    BPRINT (" STOP    " + " - " + "Stops a running program  Continue with RESUME" + Chr(13))
    BPRINT (" RESUME    " + " - " + "Resumes a running program at the specified line." + Chr(13))
    BPRINT (" DEBUG    " + " - " + "Prints text to the debug window." + Chr(13))
    BPRINT (" GOSUB  " + " - " + "GOSUB <LINE NUMBER>" + Chr(13))
    BPRINT (" RETURN " + " - " + "RETURN'S from GOSUB" + Chr(13))
    BPRINT ("Wish List...    " + Chr(13))
    BPRINT (" ELSE   " + " - " + "(NOT IMPLEMENTED YET)" + Chr(13))
    BPRINT (" MID    " + " - " + "portion$ = MID(stringValue$, startPosition%[, Numbytes%])" + Chr(13))
    

End Sub

Sub LoadFile()
    Dim hAsNums As Integer, f As String
    'Runs a *New
'    Call CLEARVARS ' clear program
    Dim i As Integer
    For i = 1 To 1999
        PGM(i) = ""
    Next i

'FROM variable or from literal
        ' -------------------------------------------------
        ' String literal
        ' -------------------------------------------------
        If TOKTYPE = TOK_STRING Then

            f = TOK
            Call GETSYM

        ' -------------------------------------------------
        ' Declared variable
        ' -------------------------------------------------
        ElseIf FindVariable(TOK) >= 0 Then

            f = GetVariableValue(TOK, True)

            Call GETSYM

        Else
            BPRINT "Syntax: LOAD ""filename"""
            Exit Sub
        End If


    If f = "" Then
        BPRINT ("Syntax: LOAD " + Chr(34) + "<filename>" + Chr(34))
        Exit Sub
    End If

    'If the extension is not included, append it and use it.
    If InStr(UCase$(f), ".BAS") = 0 Then
        f = f + ".BAS"
    End If
    If FileExists(f) Then
        Open f For Input As #1
    Else
        BPRINT ("File does not exist")
        Exit Sub
    End If
    i = 0
    While Not EOF(1)
        Line Input #1, PGM(0)
        If PGM(0) <> "" Then
            PGM(0) = LTrim$(PGM(0))
            If hAsNums = 0 Then
                If Left$(PGM(0), 1) >= "0" And Left$(PGM(0), 1) <= "9" Then
                    hAsNums = 1
                    'Left side is a POSITIVE number
                    'PRINT "THIS FILE HAS NUMBERS: PGM(0)="; PGM(0) 'Debug code
                Else
                    'Add the number in multiples of 10
                    i = i + 1
                    PGM(0) = Str$(i * 10) + " " + PGM(0)
                    'PRINT "ADDED NUMBERS: PGM(0) ="; PGM(0)  'Debug code
                End If
            End If
            Call INITGETSYM(0)
            'This only works for lines in a file that has numbers... you can include a line without a number
            'and it will be executed immediately.  RUN as a last line will run the program after it's loaded.
            If IsDigit(Left(TOK, 1)) Then
                Call VALIDLINENUM
                PGM(NUM) = Mid$(PGM(0), TEXTP, Len(PGM(0)) - TEXTP + 1)
                Consola.CodePrint CStr(NUM), PGM(NUM), ""
            Else
                DOCMD
            End If
            PGM(0) = ""
        End If
    Wend
    TOK = ""
    Close #1

    BPRINT ""
    BPRINT ("Load Success")
    BPRINT ""
End Sub

Sub SaveFile()
    'Stolen from Print Statement
    Dim f As String
    Dim PRINTNL As Integer
    PRINTNL = 1
    If TOKTYPE = TOK_STRING Then
    
        f = TOK
        Call GETSYM
    
    ' -------------------------------------------------
    ' Declared variable
    ' -------------------------------------------------
    ElseIf FindVariable(TOK) >= 0 Then
    
        f = GetVariableValue(TOK, True)
        Call GETSYM
    
    Else
    
        BPRINT "Syntax: SAVE ""filename"""
        Exit Sub
    
    End If
    
    If f = "" Then
        BPRINT "Syntax: SAVE ""filename"""
        Exit Sub
    End If
    
    'If the extension is not included, append it and use it.
    If InStr(f, ".BAS") = 0 Then
        f = f + ".bas"
    End If
    Open f For Output As #1

    Dim i As Integer
    For i = 1 To 1999
        If PGM(i) <> "" Then
            Print #1, LTrim$(Str$(i)) + " " + PGM(i)
        End If
    Next i
    Close
    BPRINT ""
    BPRINT (f + " Saved !")
    BPRINT ""
End Sub

