Attribute VB_Name = "mStatements"
Option Explicit
Private ErrorSTRING As String

'5/16/2026 - Removed automatic A-Z integers
Sub INPUTSTMT()
    LastFunction = ThisFunction
    ThisFunction = "INPUTSTMT"
    
    Dim VAR As Integer
    Dim VarName As String
    Dim isString As Boolean

    Dim varIndex As Integer
    Dim Z As String

    Dim isArray As Integer
    Dim arrayIndex As Integer

    ' -------------------------------------------------
    ' Prompt handling (unchanged)
    ' -------------------------------------------------
    If TOKTYPE = TOK_STRING Then

        PRINTL TOK & ";"
        Call GETSYM
        Call EXPECT(",")

    Else

        PRINTL "? ;"

    End If

    ' -------------------------------------------------
    ' Get variable name
    ' -------------------------------------------------
    VarName = TOK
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
    If Len(VarName) > 1 Or (VarName >= "A" And VarName <= "Z") Then

        varIndex = FindVariable(VarName)

        If varIndex >= 0 Then

            ' -------------------------------------------------
            ' Declared variable
            ' -------------------------------------------------
            If Variables(varIndex).isArray Then

                ' ARRAY ASSIGNMENT
                If isArray = 0 Then

                    ErrorSTRING = "INPUTSTMT():ARRAY INDEX EXPECTED"
                    Report ErrorSTRING, ThisFunction, LastFunction
                    ERRORS = 1
                    Exit Sub

                End If

                If arrayIndex < 0 Or arrayIndex > Variables(varIndex).arraySize Then

                    ErrorSTRING = "INPUTSTMT():ARRAY INDEX OUT OF RANGE"
                    Report ErrorSTRING, ThisFunction, LastFunction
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

                    ErrorSTRING = "INPUTSTMT():VARIABLE IS NOT AN ARRAY"
                    Report ErrorSTRING, ThisFunction, LastFunction
                    ERRORS = 1
                    Exit Sub

                End If

                If Variables(varIndex).varType = 1 Then
                    Variables(varIndex).StrValue = Z
                Else
                    Variables(varIndex).IntValue = CInt(Z)
                End If

            End If

            Exit Sub

        End If

        Exit Sub

    End If

End Sub

'5/22/2026
' =========================================================
' LINE INPUT #n, var$
'
' LINE INPUT #1, A$
' =========================================================
Public Sub LINEINPUTSTMT()
   
    Dim inputNum As Integer
    Dim inputVar As String
    Dim inputIndex As Integer
    Dim inputText As String

    Call EXPECT("#")

    inputNum = EXPRESSION()

    Call EXPECT(",")

    inputVar = TOK

    inputIndex = FindVariable(inputVar)

    If inputIndex < 0 Then
        ErrorSTRING = "LINEINPUTSTMT():UNKNOWN VARIABLE " + inputVar
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    If Variables(inputIndex).varType <> 1 Then
        ErrorSTRING = "LINEINPUTSTMT():STRING VARIABLE REQUIRED"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    Call GETSYM

    Line Input #inputNum, inputText

    Variables(inputIndex).StrValue = inputText

End Sub

Public Sub CLOSESTMT()
' =========================================================
' CLOSE
'
' CLOSE #1
' =========================================================
    Dim closeNum As Integer

    Call EXPECT("#")

    closeNum = EXPRESSION()

    If IsFileOpen(closeNum) = 0 Then
        ErrorSTRING = "CLOSESTMT():FILE NOT OPEN"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    Close #closeNum

    FILES(closeNum).InUse = 0
    FILES(closeNum).Mode = ""
    FILES(closeNum).FilePath = ""

End Sub

Public Sub OPENSTMT()
' =========================================================
' OPEN
'
' OPEN "test.txt" FOR INPUT AS #1
' OPEN "test.txt" FOR OUTPUT AS #1
' =========================================================

    Dim fName As String
    Dim fMode As String
    Dim fNum As Integer

    fName = STRINGEXPR()

    Call EXPECT("FOR")

    If MATCH("INPUT") Then
        fMode = "INPUT"
    ElseIf MATCH("OUTPUT") Then
        fMode = "OUTPUT"
    Else
        ErrorSTRING = "OPENSTMT():EXPECTED INPUT OR OUTPUT"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    Call EXPECT("AS")
    Call EXPECT("#")

    fNum = EXPRESSION()

    If fNum < 1 Or fNum > 16 Then
        ErrorSTRING = "OPENSTMT():INVALID FILE NUMBER"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    If fMode = "INPUT" Then
        Open fName For Input As #fNum
    Else
        Open fName For Output As #fNum
    End If

    FILES(fNum).InUse = 1
    FILES(fNum).Mode = fMode
    FILES(fNum).FilePath = fName

End Sub

'6/4/2026 - working... moved over to PRINTL, and PRINTL
Sub PRINTSTMT()

    LastFunction = ThisFunction
    ThisFunction = "PRINTSTMT"

    Dim printNum As Integer
    Dim intPRINTNL As Integer
    Dim VarName As String

    ' =========================================================
    ' PRINT #n, expr
    ' =========================================================
    If MATCH("#") Then

        printNum = EXPRESSION()

        Call EXPECT(",")

        If ERRORS <> 0 Then Exit Sub

        ' -----------------------------
        ' UDT MEMBER
        ' -----------------------------
        If TOKTYPE = TOK_IDENT Then

            VarName = TOK

            If FindUDTVariable(VarName) >= 0 Then

                Call GETSYM

                If TOK = "." Then

                    Call PRINTUDTMember(VarName, printNum)

                    Exit Sub

                End If

            End If

        End If

        ' -----------------------------
        ' EXISTING CODE
        ' -----------------------------
        If TOKTYPE = TOK_STRING Then

            Print #printNum, STRINGEXPR()

        ElseIf TOKTYPE = TOK_IDENT Then

            If FindVariable(TOK) >= 0 Then

                If Variables(FindVariable(TOK)).varType = 1 Then
                    Print #printNum, STRINGEXPR()
                Else
                    Print #printNum, EXPRESSION()
                End If

            Else

                Print #printNum, EXPRESSION()

            End If

        Else

            Print #printNum, EXPRESSION()

        End If

        Exit Sub

    Else

        ' =====================================================
        ' SCREEN OUTPUT
        ' =====================================================
        intPRINTNL = 1

        Do While TOK <> ""

            intPRINTNL = 1

            ' -----------------------------
            ' UDT MEMBER
            ' -----------------------------
            If TOKTYPE = TOK_IDENT Then

                VarName = TOK

                If FindUDTVariable(VarName) >= 0 Then

                    Call GETSYM

                    If TOK = "." Then

                        Call PRINTUDTMember(VarName)

                        GoTo HandleSeparator

                    End If

                End If

            End If

            ' -----------------------------
            ' EXISTING CODE
            ' -----------------------------
            If IsStringExpressionStart(TOK) Then

                PRINTL STRINGEXPR() '& ";"

            Else

                PRINTL CStr(EXPRESSION()) '& ";"

            End If

HandleSeparator:

            If MATCH(",") = 0 And MATCH(";") = 0 Then
                Exit Do
            End If

            intPRINTNL = 0

        Loop

        If intPRINTNL <> 0 Then
            PRINTNL ""
        End If

    End If

End Sub

'5/22/2026
Sub FILESSTMT()
    LastFunction = ThisFunction
    ThisFunction = "FILESSTMT"
    
            If TOK = "" Then
                DebugConsole.ListDirectory TOK
            Else
    
            ' -------------------------------------------------
            ' String expressions
            ' -------------------------------------------------
            If TOKTYPE = TOK_STRING Or _
               UCase$(TOK) = "MID" Or _
               UCase$(TOK) = "CHR" Then
    
                DebugConsole.ListDirectory STRINGEXPR() '& ";"
    
            ' -------------------------------------------------
            ' Declared STRING variables / arrays
            ' -------------------------------------------------
            ElseIf FindVariable(TOK) >= 0 Then
    
                Dim varIndex As Integer
    
                varIndex = FindVariable(TOK)
    
                If Variables(varIndex).varType = 1 Then
    
                    DebugConsole.ListDirectory STRINGEXPR() '& ";"
    
                Else
    
                    DebugConsole.ListDirectory CStr(EXPRESSION()) '& ";"
    
                End If
    
             End If
    
         End If
End Sub

'5/29/2026
Sub EDITSTMT()
    LastFunction = ThisFunction
    ThisFunction = "EDITSTMT"
    
    Dim hAsNums As Integer
    Dim f As String
    Dim I As Integer

    ' ----------------------------------------
    ' Parse filename as STRING expression
    ' ----------------------------------------
    If TOK = "" Then
        f = LoadedFileName
    Else
        f = STRINGEXPR()
    End If

    If f = "" Then
        PRINTNL ("Syntax: EDIT " + Chr(34) + "<filename>" + Chr(34))
        Exit Sub
    End If

    'If no extension make it a .bas
    If InStr(UCase$(f), ".") = 0 Then
        f = f + ".BAS"
    End If

    If FileExists(f) Then
        'LoadedFileName = f
        DebugConsole.LoadDoc f
    Else
        ErrorSTRING = "File does not exist"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    I = 0

    PRINTNL ""
    PRINTNL ("Load Success See Edit Window for the file.  Inside the editor:")
    PRINTNL ("CTRL+n:    : New File")
    PRINTNL ("CTRL+o:    : Open File")
    PRINTNL ("CTRL+s:    : Save File")
    PRINTNL ""

End Sub

'5/22/2026
Sub CHDIRSTMT()
    LastFunction = ThisFunction
    ThisFunction = "CHDIRSTMT"
    
            If TOK = "" Then
                PRINTNL CurDir$
            Else
    
            ' -------------------------------------------------
            ' String expressions
            ' -------------------------------------------------
            If TOKTYPE = TOK_STRING Or _
               UCase$(TOK) = "MID" Or _
               UCase$(TOK) = "CHR" Then
    
                DebugConsole.CD STRINGEXPR() '& ";"
    
            ' -------------------------------------------------
            ' Declared STRING variables / arrays
            ' -------------------------------------------------
            ElseIf FindVariable(TOK) >= 0 Then
    
                Dim varIndex As Integer
    
                varIndex = FindVariable(TOK)
    
                If Variables(varIndex).varType = 1 Then
    
                    DebugConsole.CD STRINGEXPR() '& ";"
    
                Else
    
                    DebugConsole.CD CStr(EXPRESSION()) '& ";"
    
                End If
    
  
            End If
  
        End If
        Call AddToSysVars("CurDir", CurDir$)
End Sub

'5/26/2026
Sub SHELLSTMT()
    LastFunction = ThisFunction
    ThisFunction = "SHELLSTMT"
    
Dim a As Double
            If TOK = "" Then
                PRINTNL CurDir$
                a = Shell("cmd /k")
            Else
    
            ' -------------------------------------------------
            ' String expressions
            ' -------------------------------------------------
            If TOKTYPE = TOK_STRING Or _
               UCase$(TOK) = "MID" Or _
               UCase$(TOK) = "CHR" Then
    
                a = Shell(STRINGEXPR())
                'DebugConsole.CD STRINGEXPR() '& ";"
    
            ' -------------------------------------------------
            ' Declared STRING variables / arrays
            ' -------------------------------------------------
            ElseIf FindVariable(TOK) >= 0 Then
    
                Dim varIndex As Integer
    
                varIndex = FindVariable(TOK)
    
                If Variables(varIndex).varType = 1 Then
                    a = Shell(STRINGEXPR())
                Else
                    a = Shell(CStr(EXPRESSION()))
                End If
            End If
        End If
End Sub


'5/13/2026 - for DEF FN
Sub DEFFNSTMT()
    LastFunction = ThisFunction
    ThisFunction = "DEFFNSTMT"
    
    Dim fName As String
    Dim idx As Integer
    Dim P As Integer

    fName = TOK
    Call GETSYM

    idx = FuncCount
    FuncCount = FuncCount + 1

    Functions(idx).Name = fName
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
    Dim SCAN As Integer
    SCAN = CURLINE

    Do While SCAN <= (MAX_LINES - 1)
        Call INITGETSYM(SCAN)

        If MATCH("END") Then
            If MATCH("FN") Then
                Functions(idx).EndLine = SCAN
                Exit Do
            End If
        End If

        SCAN = SCAN + 1
    Loop

    Functions(idx).LocalCount = Functions(idx).LocalCount + 1
    Functions(idx).Locals(Functions(idx).LocalCount - 1).Name = fName
    Functions(idx).Locals(Functions(idx).LocalCount - 1).IsDeclared = True

End Sub

Sub GOTOLINE()
    LastFunction = ThisFunction
    ThisFunction = "GOTOLINE"
    
    Call VALIDLINENUM
    Call INITGETSYM(NUM)
End Sub

Sub GOTOSTMT()
    LastFunction = ThisFunction
    ThisFunction = "GOTOSTMT"
    
    'Debug.Print TokTypeToName(TOKTYPE)
    If TOKTYPE = TOK_NUMBER Then 'If IsDigit(Left(TOK, 1))
        Call GOTOLINE
        Exit Sub
    End If
    
    ErrorSTRING = "GOTOSTMT():LINE NUMBER MUST FOLLOW GOTO"
    Report ErrorSTRING, ThisFunction, LastFunction
    
    ERRORS = 1
End Sub

' ------------------------------------------------------------
' DIM Statement ver 2 Parsing Function/UDT etc
' ------------------------------------------------------------
'6/3/2026 DIMSTMT altered for UDT's
'5/13/2026 - DIMSTMT altered for Arrays
Sub DIMSTMT()
    LastFunction = ThisFunction
    ThisFunction = "DIMSTMT"

    Dim VarName As String
    Dim varType As Integer      ' 0 = integer, 1 = string

    Dim isArray As Integer
    Dim arraySize As Integer

    ' -------------------------------------------------
    ' Parse variable name
    ' -------------------------------------------------
    VarName = TOK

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
            ErrorSTRING = "ARRAY SIZE MUST BE ZERO OR GREATER"
            Report ErrorSTRING, ThisFunction, LastFunction
            ERRORS = 1
            Exit Sub
        End If

    Else

        isArray = 0
        arraySize = 0

    End If

    '5/21/2026 - just crappy shortcut code to declare vars using $ and %.
    If (Right$(VarName, 1) = "%") Or (Right$(VarName, 1) = "$") Then
        If Right$(VarName, 1) = "%" Then
            varType = 0
        ElseIf Right$(VarName, 1) = "$" Then
            varType = 1
        Else
            GoTo MatchAS
        End If
        GoTo DeclarVar
    End If

MatchAS:

    ' -------------------------------------------------
    ' Expect AS keyword
    ' -------------------------------------------------
    If MATCH("AS") Then
        'we continue... life is good.
    Else
        ErrorSTRING = "DIMSTMT():EXPECTED 'AS' KEYWORD AFTER VARIABLE NAME"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    ' -------------------------------------------------
    ' Get variable type
    ' -------------------------------------------------
        If UCase$(TOK) = "INTEGER" Then
        
            varType = 0
        
        ElseIf UCase$(TOK) = "STRING" Then
        
            varType = 1
        
        ElseIf FindUDT(TOK) >= 0 Then
        
            DeclareUDTVariable _
                VarName, _
                FindUDT(TOK)
        
            Call SkipToEOL
        
            Exit Sub
        
        Else
        
            ErrorSTRING = "DIMSTMT():UNKNOWN TYPE"
            Report ErrorSTRING, ThisFunction, LastFunction
            ERRORS = 1
        
            Exit Sub
        
        End If
DeclarVar:
    ' -------------------------------------------------
    ' Declare variable / array
    ' -------------------------------------------------
    Call DeclareVariable(VarName, varType, isArray, arraySize)

    ' -------------------------------------------------
    ' Move to next token
    ' -------------------------------------------------
    '5/25/2026 - Testing new codee here
    'Call GETSYM
    Call SkipToEOL
    
End Sub

'5/22/2026
Sub DIMSTMT_LOCAL()

    LastFunction = ThisFunction
    ThisFunction = "DIMSTMT_LOCAL"

    Dim VarName As String
    Dim varType As Integer
    Dim isArray As Integer
    Dim arraySize As Integer

    ' ----------------------------------------
    ' Parse variable name
    ' ----------------------------------------
    VarName = TOK
    Call GETSYM

    ' ----------------------------------------
    ' Optional array declaration
    ' LOCAL myArray(10) AS INTEGER
    ' ----------------------------------------
    If MATCH("(") Then

        isArray = 1
        arraySize = EXPRESSION()
        Call EXPECT(")")

        If ERRORS <> 0 Then Exit Sub

        If arraySize < 0 Then
            ErrorSTRING = "DIMSTMT_LOCAL():ARRAY SIZE MUST BE ZERO OR GREATER"
            Report ErrorSTRING, ThisFunction, LastFunction
            ERRORS = 1
            Exit Sub
        End If

    Else

        isArray = 0
        arraySize = 0

    End If

    ' ----------------------------------------
    ' Shortcut suffix support
    ' ----------------------------------------
    If (Right$(VarName, 1) = "%") Or _
       (Right$(VarName, 1) = "$") Then

        If Right$(VarName, 1) = "%" Then
            varType = 0
        Else
            varType = 1
        End If

        ' strip suffix to match DIM behavior consistency
        VarName = Left$(VarName, Len(VarName) - 1)

        GoTo DECLARE_LOCAL

    End If

MATCH_AS:

    ' ----------------------------------------
    ' AS keyword
    ' ----------------------------------------
    If MATCH("AS") Then
        ' ok
    Else
        ErrorSTRING = "DIMSTMT_LOCAL():EXPECTED 'AS' KEYWORD AFTER VARIABLE NAME"" -->" & TOK & "<-- "
        Report ErrorSTRING, ThisFunction, LastFunction

        ERRORS = 1
        Exit Sub
    End If

    ' ----------------------------------------
    ' Type resolution
    ' ----------------------------------------
    If UCase$(TOK) = "INTEGER" Then
        varType = 0
    ElseIf UCase$(TOK) = "STRING" Then
        varType = 1
    Else
        ErrorSTRING = "DIMSTMT_LOCAL():EXPECTED 'INTEGER' OR 'STRING' AFTER 'AS' KEYWORD"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    ' consume type token
    Call GETSYM

DECLARE_LOCAL:

    ' ----------------------------------------
    ' FINAL: declare local
    ' ----------------------------------------
    Call AddLocalVariable(CurrentFunction, _
                          VarName, _
                          varType, _
                          isArray, _
                          arraySize)

    ' ----------------------------------------
    ' CRITICAL: fully advance token stream
    ' (match DIMSTMT behavior)
    ' ----------------------------------------
    'Call GETSYM
    Call SkipToEOL
End Sub

Sub GOSUBSTMT()
    LastFunction = ThisFunction
    ThisFunction = "GOSUBSTMT"
    
    If GOSUBSP >= 100 Then
        ErrorSTRING = "GOSUBSTMT():GOSUB STACK OVERFLOW"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    If Not IsDigit(Left$(TOK, 1)) Then
        ErrorSTRING = "LINE NUMBER MUST FOLLOW GOSUB"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    GOSUBSP = GOSUBSP + 1

    ' save next executable line
    GOSUBSTACK(GOSUBSP) = CURLINE + 1

    Call GOTOLINE

End Sub

Sub RETURNSTMT()

    LastFunction = ThisFunction
    ThisFunction = "RETURNSTMT"
    
    If GOSUBSP <= 0 Then
        ErrorSTRING = "RETURNSTMT():RETURN WITHOUT GOSUB"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    Call INITGETSYM(GOSUBSTACK(GOSUBSP))

    GOSUBSP = GOSUBSP - 1

End Sub

'5/31/2026
Sub IFSTMT()
    LastFunction = ThisFunction
    ThisFunction = "IFSTMT"

    Dim cond As Integer
    Dim lineHasRemainder As Integer
    Dim B As Integer
    
    cond = BOOLEXPR()

    B = MATCH("THEN")
    
    ' -----------------------------------------
    ' BLOCK IF (no remainder after THEN)
    ' -----------------------------------------
    If TOK = "" Then

        IFSP = IFSP + 1

        If IFSP >= 100 Then
            ErrorSTRING = "IFSTMT():IF STACK OVERFLOW"
            Report ErrorSTRING, ThisFunction, LastFunction
            ERRORS = 1
            Exit Sub
        End If

        IFSTACK(IFSP) = cond

        ' FALSE => skip to ELSE or END IF
        If cond = 0 Then
            Call SkipToElseOrEndIf
        End If

        Exit Sub

    End If

    ' -----------------------------------------
    ' SINGLE LINE IF
    ' -----------------------------------------

    If cond = 0 Then
        Call SkipToEOL
        Exit Sub
    End If
    
    'If numeric, do a goto... otherwise EXECSTMT
    If TOKTYPE = TOK_NUMBER Then
        Call GOTOLINE
    Else
        EXECSTMT
    End If
    
End Sub

'5/31/2026 working... just before block if statements.
'Sub IFSTMT()
'    LastFunction = ThisFunction
'    ThisFunction = "IFSTMT"
'
'    Dim B As Integer
'
'    If BOOLEXPR() = 0 Then
'        Call SkipToEOL
'        Exit Sub
'    End If
'
'    B = MATCH("THEN")
'
'    If TOKTYPE = TOK_NUMBER Then
'        Call GOTOLINE
'    Else
'        EXECSTMT
'    End If
'
'End Sub

'5/31/2026
Sub ELSESTMT()

    If IFSP <= 0 Then
        ErrorSTRING = "ELSESTMT():ELSE WITHOUT IF"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    ' If previous IF was TRUE, skip ELSE block
    If IFSTACK(IFSP) <> 0 Then
        Call SkipToEndIf
        Exit Sub
    End If

End Sub

'5/31/2026
Sub ENDIFSTMT()

    If IFSP <= 0 Then
        ErrorSTRING = "ENDIFSTMT():END IF WITHOUT IF"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    IFSP = IFSP - 1

End Sub

'5/31/2026
Sub SkipToEndIf()

    Dim depth As Integer
    Dim saveLine As Integer

    depth = 0
    saveLine = CURLINE

SCAN:

    saveLine = saveLine + 1

    If saveLine > (MAX_LINES - 1) Then
        ErrorSTRING = "SKIPTOENDIF():saveLine > MAX_LINES"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    If PGM(saveLine) = "" Then GoTo SCAN

    Call INITGETSYM(saveLine)

    If MATCH("IF") Then
        depth = depth + 1
        GoTo SCAN
    End If

    If MATCH("END") Then
        If MATCH("IF") Then

            If depth = 0 Then
                Call INITGETSYM(saveLine + 1)
                Exit Sub
            End If

            depth = depth - 1

        End If
    End If

    GoTo SCAN

End Sub

'5/31/2026
Sub SkipToElseOrEndIf()

    Dim depth As Integer
    Dim saveLine As Integer

    depth = 0
    saveLine = CURLINE

SCAN:

    saveLine = saveLine + 1

    If saveLine > (MAX_LINES - 1) Then
        ErrorSTRING = "SKIPTOELSEORENDIF():saveLine>MAX_LINES-1"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    If PGM(saveLine) = "" Then GoTo SCAN

    Call INITGETSYM(saveLine)

    If MATCH("IF") Then
        depth = depth + 1
        GoTo SCAN
    End If

    If MATCH("END") Then
        If MATCH("IF") Then
            If depth = 0 Then
                Call INITGETSYM(saveLine + 1)
                Exit Sub
            End If
            depth = depth - 1
        End If
    End If

    If depth = 0 Then
        If MATCH("ELSE") Then
            Call INITGETSYM(saveLine + 1)
            Exit Sub
        End If
    End If

    GoTo SCAN

End Sub

'5/13/2026 - For Statement added just after arrays
Sub FORSTMT()
    LastFunction = ThisFunction
    ThisFunction = "FORSTMT"
    
    Dim VarName As String
    Dim varIndex As Integer
    Dim startVal As Integer
    Dim endVal As Integer
    Dim stepVal As Integer

    ' -----------------------------------------
    ' Get loop variable
    ' -----------------------------------------
    VarName = TOK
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

    varIndex = FindVariable(VarName)

    If varIndex < 0 Then
        ErrorSTRING = "FORSTMT():UNDECLARED VARIABLE IN FOR LOOP"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    If FORSP >= 100 Then
        ErrorSTRING = "FORSTMT():FOR STACK OVERFLOW"
        Report ErrorSTRING, ThisFunction, LastFunction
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

    FORVAR(FORSP) = VarName
    FORLIMIT(FORSP) = endVal
    FORSTEP(FORSP) = stepVal

    ' CRITICAL FIX:
    ' store the line of FOR so NEXT can reliably return to FOR+1 execution point
    FORSTACK(FORSP) = CURLINE

End Sub

'5/13/2026 - Added
Sub NEXTSTMT()
    LastFunction = ThisFunction
    ThisFunction = "NEXTSTMT"
    
    Dim VarName As String
    Dim varIndex As Integer
    Dim StartLine As Integer

    VarName = TOK
    Call GETSYM

    varIndex = FindVariable(VarName)

    If varIndex < 0 Then
        ErrorSTRING = "NEXTSTMT():NEXT WITHOUT FOR VARIABLE"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    If FORSP <= 0 Then
        ErrorSTRING = "NEXTSTMT():FOR STACK UNDERFLOW"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    ' -----------------------------------------
    ' Validate matching FOR/NEXT pair
    ' -----------------------------------------
    If FORVAR(FORSP) <> VarName Then
        ErrorSTRING = "NEXT DOES NOT MATCH CURRENT FOR"
        Report ErrorSTRING, ThisFunction, LastFunction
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
    LastFunction = ThisFunction
    ThisFunction = "EXITFORSTMT"
    
    Dim depth As Integer
    Dim saveLine As Integer

    If FORSP <= 0 Then
        ErrorSTRING = "EXITFORSTMT():EXIT FOR WITHOUT ACTIVE FOR"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub
    End If

    depth = 0
    saveLine = CURLINE

SCANNEXT:

    saveLine = saveLine + 1

    If saveLine > (MAX_LINES - 1) Then
        ErrorSTRING = "EXITFORSTMT():EXIT FOR COULD NOT FIND MATCHING NEXT"
        Report ErrorSTRING, ThisFunction, LastFunction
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
    LastFunction = ThisFunction
    ThisFunction = "LOCATESTMT"
    
    Dim y As Integer, x As Integer, B As Integer
    'Can be an expression, number, or variable.
    'Simple version: No error checking.  Only accepts expression which can be... 7,7 or 6+1,7

    y = EXPRESSION()
    If MATCH(",") = 0 Then
    'no second arg
    Locate y
    Else
    x = EXPRESSION()
    Locate y, x
    End If
 
 End Sub

Sub COLORSTMT()
    LastFunction = ThisFunction
    ThisFunction = "COLORSTMT"
    
    Dim y As Integer, x As Integer, B As Integer
    'Can be an expression, number, or variable.
    'Simple version: No error checking.  Only accepts expression which can be... 7,7 or 6+1,7

    y = EXPRESSION()
    If MATCH(",") = 0 Then
    'no second arg
    COLOR y
    Else
    x = EXPRESSION()
    COLOR y, x
    End If
 
 End Sub

Sub ENVIRONSTMT()
    'Syntax: Environ MYVAR, "MYVALUE"
    'QB Syntax: ENVIRON "PATH=A:\SALES;A:\ACCOUNTING"
    LastFunction = ThisFunction
    ThisFunction = "ENVIRONSTMT"
    Dim K As String
    Dim v As String

    'Call GETSYM   ' skip "ENVIRON"

    ' ----------------------------------------
    ' KEY
    ' ----------------------------------------
    K = STRINGEXPR()

    Call EXPECT(",")

    ' ----------------------------------------
    ' VALUE
    ' ----------------------------------------
    v = STRINGEXPR()

    ' ----------------------------------------
    ' APPLY
    ' ----------------------------------------
    Call SetEnvironmentVariable(K, v)

End Sub
