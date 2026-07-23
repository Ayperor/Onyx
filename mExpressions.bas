Attribute VB_Name = "mExpressions"
Option Explicit
Private ErrorSTRING As String

Private IntrinsicStringFunctions As Variant
Private IntrinsicNumericFunctions As Variant

Public Sub InitIntrinsics()

    IntrinsicStringFunctions = Array( _
        "LCASE", _
        "UCASE", _
        "MID", _
        "LEFT", _
        "RIGHT", _
        "CHR", _
        "ENVIRON", _
        "STR", _
        "REPLACE", _
        "SYSVARS")

    IntrinsicNumericFunctions = Array( _
        "ASC", _
        "INSTR", _
        "LEN", _
        "EOF", _
        "FREEFILE", _
        "LBOUND", _
        "UBOUND", _
        "VAL", _
        "INSTR", _
        "FILEEXISTS", _
        "DIREXISTS")

End Sub

Function EXPRESSION%()
    LastFunction = ThisFunction
    ThisFunction = "EXPRESSION%"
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

Function ADDEXPR%()
    LastFunction = ThisFunction
    ThisFunction = "ADDEXPR%"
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

Function TERM%()
    LastFunction = ThisFunction
    ThisFunction = "TERM%"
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

'5/14/2026
' ------------------------------------------------------------
' FACTOR%
' Numeric expression parser with:
' - arrays
' - LEN()
' - user defined functions
' - function variables
' ------------------------------------------------------------
Function FACTOR%()
    LastFunction = ThisFunction
    ThisFunction = "FACTOR%"
    Debug.Print "FACTOR:", TOK, TOKTYPE
    '6/3/2026
    Dim constIndex As Integer
    
    Dim varIndex As Integer
    Dim isString As Boolean
    Dim varValue As Variant

    Dim VarName As String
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

    'Debug.Print TokTypeToName(TOKTYPE)
    If TOKTYPE = TOK_NUMBER Then 'If IsDigit(Left(TOK, 1))
        FACTOR% = NUM
        Call GETSYM
        Exit Function
    End If

    '-------------[Intrinsic functions that return a number]-------------
    ' ----------------------------------------
    ' ASC()
    ' ----------------------------------------
    If UCase$(TOK) = "ASC" Then

        Call GETSYM
        Call EXPECT("(")

        FACTOR% = Asc(STRINGEXPR())

        Call EXPECT(")")

        Exit Function

    End If

'    ' ----------------------------------------
'    ' CINT() - Not quite right
'    ' ----------------------------------------
'    If UCase$(TOK) = "CINT" Then
'
'        Call GETSYM
'        Call EXPECT("(")
'
'        FACTOR% = CInt(STRINGEXPR())
'
'        Call EXPECT(")")
'
'        Exit Function
'
'    End If
    
    
    ' ----------------------------------------
    ' FILEEXISTS()
    ' ----------------------------------------
    If UCase$(TOK) = "FILEEXISTS" Then
    
        Dim FileName As String
    
        Call GETSYM
        Call EXPECT("(")
    
        FileName = STRINGEXPR()
    
        Call EXPECT(")")
    
        FACTOR% = FileExists(FileName)
    
        Exit Function
    
    End If

    ' ----------------------------------------
    ' FOLDEREXISTS()
    ' ----------------------------------------
    If UCase$(TOK) = "DIREXISTS" Then
    
        Dim FolderName As String
    
        Call GETSYM
        Call EXPECT("(")
    
        FolderName = STRINGEXPR()
    
        Call EXPECT(")")
    
        FACTOR% = DirExists(FolderName)
    
        Exit Function
    
    End If

    ' ----------------------------------------
    ' INSTR()
    ' ----------------------------------------
    If UCase$(TOK) = "INSTR" Then
    
        Dim SearchText As String
        Dim FindText As String
    
        Call GETSYM
        Call EXPECT("(")
    
        SearchText = STRINGEXPR()
    
        Call EXPECT(",")
    
        FindText = STRINGEXPR()
    
        Call EXPECT(")")
    
        FACTOR% = InStr(SearchText, FindText)
    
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
    ' EOF()
    ' ----------------------------------------
    If UCase$(TOK) = "EOF" Then
    
        Call GETSYM
        Call EXPECT("(")
    
        FACTOR% = BASIC_EOF(EXPRESSION())
    
        Call EXPECT(")")
    
        Exit Function
    
    End If

    If UCase$(TOK) = "UBOUND" Then
    
        Call GETSYM
        Call EXPECT("(")
    
        FACTOR% = UBOUND_IMPL()
    
        Call EXPECT(")")
        Exit Function
    
    End If
    
    If UCase$(TOK) = "LBOUND" Then
    
        Call GETSYM
        Call EXPECT("(")
    
        FACTOR% = LBOUND_IMPL()
    
        Call EXPECT(")")
        Exit Function
    
    End If
    
    ' ----------------------------------------
    ' FREEFILE()
    ' ----------------------------------------
    If UCase$(TOK) = "FREEFILE" Then
    
        Call GETSYM
        Call EXPECT("(")
        Call EXPECT(")")
    
        FACTOR% = FreeFile()
    
        Exit Function
    
    End If

    ' ----------------------------------------
    ' VAL()
    ' ----------------------------------------
    If UCase$(TOK) = "VAL" Then
    
        Dim S As String
    
        Call GETSYM
        Call EXPECT("(")
    
        S = STRINGEXPR()
    
        Call EXPECT(")")
    
        FACTOR% = Val(S)
    
        Exit Function
    
    End If

    ' ----------------------------------------
    ' User Functions
    ' ----------------------------------------
    'Debug.Print TokTypeToName(TOKTYPE)
    If TOKTYPE = TOK_IDENT Then

        fnIndex = FindFunction(TOK)

        If fnIndex >= 0 Then

            If Functions(fnIndex).ReturnType <> 0 Then
                
                ErrorSTRING = "FACTOR%():STRING FUNCTION CANNOT BE USED IN NUMERIC EXPRESSIONS"
                Report ErrorSTRING, ThisFunction, LastFunction
                ERRORS = 1
                Exit Function

            End If

            FACTOR% = CallintFunction(fnIndex)
            
            Exit Function

        End If

    End If

    ' ----------------------------------------
    ' Variables / Arrays
    ' 6/3/2026 but first...CONSTants
    ' ----------------------------------------
    'Debug.Print TokTypeToName(TOKTYPE)
    If TOKTYPE = TOK_IDENT Then
        '6/3/2026 - Check Const table
        constIndex = FindConst(TOK)
        
        If constIndex >= 0 Then
        
            If Consts(constIndex).ValueType <> 0 Then
        
                ErrorSTRING = "STRING CONST CANNOT BE USED IN NUMERIC EXPRESSIONS"
                Report ErrorSTRING, ThisFunction, LastFunction
                ERRORS = 1
                Exit Function
        
            End If
        
            FACTOR% = Val(Consts(constIndex).Value)
        
            Call GETSYM
        
            Exit Function
        
        End If

        'Not a CONST, check variables
        VarName = TOK

    ' ----------------------------------------
    ' 6/3/2026 UDT MEMBER ACCESS
    ' ----------------------------------------
    If PeekToken() = "." Then
    
        Dim udtVarIndex As Integer
        Dim fieldName As String
        Dim fieldIndex As Integer
        Dim typeIndex As Integer
        Dim I As Integer
    
        udtVarIndex = FindUDTVariable(VarName)
    
        If udtVarIndex >= 0 Then
    
            Call GETSYM      ' consume F
            Call EXPECT(".") ' consume .
    
            fieldName = TOK
            Call GETSYM
    
            typeIndex = UDTVars(udtVarIndex).typeIndex
    
            fieldIndex = -1
    
            For I = 0 To UDTs(typeIndex).FieldCount - 1
    
                If UCase$(UDTs(typeIndex).Fields(I).Name) = _
                   UCase$(fieldName) Then
    
                    fieldIndex = I
                    Exit For
    
                End If
    
            Next I
    
            If fieldIndex < 0 Then
    
                ErrorSTRING = "FACTOR%():UNKNOWN UDT FIELD " & fieldName
                Report ErrorSTRING, ThisFunction, LastFunction
                ERRORS = 1
    
                Exit Function
    
            End If
    
            If UDTs(typeIndex).Fields(fieldIndex).varType <> 0 Then
    
                ErrorSTRING = "FACTOR%():STRING FIELD IN NUMERIC EXPRESSION"
                Report ErrorSTRING, ThisFunction, LastFunction
                ERRORS = 1
    
                Exit Function
    
            End If
    
            FACTOR% = UDTVars(udtVarIndex).Values(fieldIndex).IntValue
    
            Exit Function
    
        End If
    
    End If
    '

        ' ----------------------------------------
        ' Local function variable
        ' ----------------------------------------
        If FUNCSP > 0 Then
    
            Dim localIndex As Integer
    
            localIndex = FindLocalVariable(CurrentFunction, VarName)
    
            If localIndex >= 0 Then
    
                Call GETSYM
    
                ' ----------------------------------------
                ' Array access
                ' ----------------------------------------
                If FUNCSTACK(FUNCSP).Locals(localIndex).isArray Then
    
                    If MATCH("(") = 0 Then
    
                        ErrorSTRING = "FACTOR%():ARRAY INDEX EXPECTED"
                        Report ErrorSTRING, ThisFunction, LastFunction
                        ERRORS = 1
                        Exit Function
    
                    End If
    
                    arrayIndex = EXPRESSION()
    
                    Call EXPECT(")")
    
                    If ERRORS <> 0 Then
                        
                        Exit Function
                    End If
    
                    If arrayIndex < 0 Or _
                       arrayIndex > FUNCSTACK(FUNCSP).Locals(localIndex).arraySize Then
    
                        ErrorSTRING = "FACTOR%():ARRAY INDEX OUT OF RANGE"
                        Report ErrorSTRING, ThisFunction, LastFunction
                                                
                        ERRORS = 1
                        Exit Function
    
                    End If
    
                    If FUNCSTACK(FUNCSP).Locals(localIndex).varType <> 0 Then
    
                        ErrorSTRING = "FACTOR():STRING ARRAY CANNOT BE USED IN NUMERIC EXPRESSIONS"
                        Report ErrorSTRING, ThisFunction, LastFunction
                        
                        ERRORS = 1
                        Exit Function
    
                    End If
    
                    FACTOR% = FUNCSTACK(FUNCSP).Locals(localIndex).IntArray(arrayIndex)
                        
    
                    Exit Function
    
                End If
    
                ' ----------------------------------------
                ' Scalar integer variable
                ' ----------------------------------------
                If FUNCSTACK(FUNCSP).Locals(localIndex).varType = 1 Then
    
                    ErrorSTRING = "FACTOR%():STRING VARIABLE " + VarName + " CANNOT BE USED IN NUMERIC EXPRESSIONS"
                    Report ErrorSTRING, ThisFunction, LastFunction
                            
                    ERRORS = 1
                    Exit Function
    
                End If
    
                FACTOR% = _
                    FUNCSTACK(FUNCSP).Locals(localIndex).IntValue
    
                Exit Function
    
            End If
    
        End If
'
        varIndex = FindVariable(VarName)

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

                    ErrorSTRING = "FACTOR%():ARRAY INDEX EXPECTED"
                    Report ErrorSTRING, ThisFunction, LastFunction
                    ERRORS = 1
                    Exit Function

                End If

                arrayIndex = EXPRESSION()

                Call EXPECT(")")

                If ERRORS <> 0 Then
                    
                    Exit Function
                End If
                
                If arrayIndex < 0 Or _
                   arrayIndex > Variables(varIndex).arraySize Then

                    ErrorSTRING = "FACTOR%():ARRAY INDEX OUT OF RANGE"
                    Report ErrorSTRING, ThisFunction, LastFunction
                        
                    ERRORS = 1
                    Exit Function

                End If

                ' Integer arrays only here
                If Variables(varIndex).varType <> 0 Then

                    ErrorSTRING = "FACTOR%():STRING ARRAY CANNOT BE USED IN NUMERIC EXPRESSIONS"
                    Report ErrorSTRING, ThisFunction, LastFunction
                        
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

                ErrorSTRING = "FACTOR%():STRING VARIABLE " + VarName + " CANNOT BE USED IN NUMERIC EXPRESSIONS"
                Report ErrorSTRING, ThisFunction, LastFunction
                        
                ERRORS = 1
                Exit Function

            End If

            FACTOR% = Variables(varIndex).IntValue

            Exit Function

        End If

    End If
    
    ErrorSTRING = "FACTOR%():UNEXPECTED SYM"
    Report ErrorSTRING, ThisFunction, LastFunction
    
    ERRORS = 1

End Function

'5/9/2026
'Intrinsic String Expression Parser
Function STRINGEXPR() As String

    LastFunction = ThisFunction
    ThisFunction = "STRINGEXPR"
    
    Dim S As String

    S = STRINGFACTOR()

    Do While TOK = "+"

        Call GETSYM

        S = S & STRINGFACTOR()

    Loop

    STRINGEXPR = S

End Function

'5/19/2026
' ------------------------------------------------------------
' STRINGFACTOR
' String parser with:
' - arrays
' - MID/CHR
' - user defined functions
' - function variables
' ------------------------------------------------------------
Function STRINGFACTOR() As String
    LastFunction = ThisFunction
    ThisFunction = "STRINGFACTOR"
    
    '6/3/2026
    Dim constIndex As Integer
    
    Dim S As String
    Dim startPos As Integer
    Dim lengthVal As Integer
    Dim n As Integer

    Dim varIndex As Integer
    Dim VarName As String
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
    'Debug.Print TokTypeToName(TOKTYPE)
    If TOKTYPE = TOK_IDENT Then

        fnIndex = FindFunction(TOK)

        If fnIndex >= 0 Then

            If Functions(fnIndex).ReturnType <> 1 Then

                ErrorSTRING = "STRINGFACTOR():INTEGER FUNCTION CANNOT BE USED IN STRING EXPRESSIONS"
                Report ErrorSTRING, ThisFunction, LastFunction
                ERRORS = 1
                Exit Function

            End If

            STRINGFACTOR = CallStringFunction(fnIndex)

            Exit Function

        End If

    End If

    ' ----------------------------------------
    ' String variable / array
    ' 6/3/2026 but first CONSTants
    ' ----------------------------------------
    'Debug.Print TokTypeToName(TOKTYPE)
    If TOKTYPE = TOK_IDENT Then

        '6/3/2026 - Check our CONSTant table
        constIndex = FindConst(TOK)
        
        If constIndex >= 0 Then
        
            If Consts(constIndex).ValueType <> 1 Then
        
                ErrorSTRING = "STRINGFACTOR():INTEGER CONST CANNOT BE USED IN STRING EXPRESSIONS"
                Report ErrorSTRING, ThisFunction, LastFunction
                ERRORS = 1
                Exit Function
        
            End If
        
            STRINGFACTOR = Consts(constIndex).Value
        
            Call GETSYM
        
            Exit Function
        
        End If
        '
        VarName = TOK

    ' ----------------------------------------
    ' 6/3/2026 UDT MEMBER ACCESS
    ' ----------------------------------------
    If PeekToken() = "." Then
    
        Dim udtVarIndex As Integer
        Dim fieldName As String
        Dim fieldIndex As Integer
        Dim typeIndex As Integer
        Dim I As Integer
    
        udtVarIndex = FindUDTVariable(VarName)
    
        If udtVarIndex >= 0 Then
    
            Call GETSYM
            Call EXPECT(".")
    
            fieldName = TOK
            Call GETSYM
    
            typeIndex = UDTVars(udtVarIndex).typeIndex
    
            fieldIndex = -1
    
            For I = 0 To UDTs(typeIndex).FieldCount - 1
    
                If UCase$(UDTs(typeIndex).Fields(I).Name) = _
                   UCase$(fieldName) Then
    
                    fieldIndex = I
                    Exit For
    
                End If
    
            Next I
    
            If fieldIndex < 0 Then
    
                ErrorSTRING = "STRINGFACTOR():UNKNOWN UDT FIELD " & fieldName
                Report ErrorSTRING, ThisFunction, LastFunction
                ERRORS = 1
    
                Exit Function
    
            End If
    
            If UDTs(typeIndex).Fields(fieldIndex).varType <> 1 Then
    
                ErrorSTRING = "STRINGFACTOR():INTEGER FIELD IN STRING EXPRESSION"
                Report ErrorSTRING, ThisFunction, LastFunction
                ERRORS = 1
    
                Exit Function
    
            End If
    
            STRINGFACTOR = UDTVars(udtVarIndex).Values(fieldIndex).StrValue
    
            Exit Function
    
        End If
    
    End If

        'New inserted code to use function variables instead of globals
        ' ----------------------------------------
        ' Local function variable
        ' ----------------------------------------
        If FUNCSP > 0 Then
        
            Dim localIndex As Integer
        
            localIndex = FindLocalVariable(CurrentFunction, VarName)
        
            If localIndex >= 0 Then
        
                Call GETSYM
        
                ' ----------------------------------------
                ' Array access
                ' ----------------------------------------
                If FUNCSTACK(FUNCSP).Locals(localIndex).isArray Then
        
                    If MATCH("(") = 0 Then
        
                        ErrorSTRING = "STRINGFACTOR():ARRAY INDEX EXPECTED"
                        Report ErrorSTRING, ThisFunction, LastFunction
                        ERRORS = 1
                        Exit Function
        
                    End If
        
                    arrayIndex = EXPRESSION()
        
                    Call EXPECT(")")
        
                    If ERRORS <> 0 Then
                        
                        Exit Function
                    End If
        
                    If arrayIndex < 0 Or _
                       arrayIndex > FUNCSTACK(FUNCSP).Locals(localIndex).arraySize Then
        
                        ErrorSTRING = "STRINGFACTOR():ARRAY INDEX OUT OF RANGE"
                        Report ErrorSTRING, ThisFunction, LastFunction
                
                        ERRORS = 1
                        Exit Function
        
                    End If
        
                    If FUNCSTACK(FUNCSP).Locals(localIndex).varType <> 1 Then
        
                        ErrorSTRING = "STRINGFACTOR():INTEGER ARRAY CANNOT BE USED IN STRING EXPRESSIONS"
                        Report ErrorSTRING, ThisFunction, LastFunction
                        
                        ERRORS = 1
                        Exit Function
        
                    End If
        
                    STRINGFACTOR = _
                        FUNCSTACK(FUNCSP).Locals(localIndex).StrArray(arrayIndex)
        
                    Exit Function
        
                End If
        
                ' ----------------------------------------
                ' Scalar string variable
                ' ----------------------------------------
                If FUNCSTACK(FUNCSP).Locals(localIndex).varType = 1 Then
        
                    STRINGFACTOR = _
                        FUNCSTACK(FUNCSP).Locals(localIndex).StrValue
        
                    Exit Function
        
                End If
        
            End If
        
        End If
        
        
        '

        varIndex = FindVariable(VarName)

        If varIndex >= 0 Then

            Call GETSYM

            ' ----------------------------------------
            ' Array access
            ' ----------------------------------------
            If Variables(varIndex).isArray Then

                If MATCH("(") = 0 Then

                    ErrorSTRING = "STRINGFACTOR():ARRAY INDEX EXPECTED"
                    Report ErrorSTRING, ThisFunction, LastFunction
                        
                    ERRORS = 1
                    Exit Function

                End If

                arrayIndex = EXPRESSION()

                Call EXPECT(")")

                If ERRORS <> 0 Then
                    
                    Exit Function
                End If

                If arrayIndex < 0 Or _
                   arrayIndex > Variables(varIndex).arraySize Then

                    ErrorSTRING = "STRINGFACTOR():ARRAY INDEX OUT OF RANGE"
                    Report ErrorSTRING, ThisFunction, LastFunction
                        
                    ERRORS = 1
                    Exit Function

                End If

                If Variables(varIndex).varType <> 1 Then

                    ErrorSTRING = "STRINGFACTOR():INTEGER ARRAY CANNOT BE USED IN STRING EXPRESSIONS"
                    Report ErrorSTRING, ThisFunction, LastFunction
                        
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

                STRINGFACTOR = Variables(varIndex).StrValue
                Exit Function

            End If

        End If

    End If

    '--------------[Intrinsic String Functions]--------------
    ' ----------------------------------------
    ' MID()
    ' ----------------------------------------
    If UCase$(TOK) = "MID" Or UCase$(TOK) = "MID$" Then

        Call GETSYM
        Call EXPECT("(")

        S = STRINGEXPR()

        Call EXPECT(",")

        startPos = EXPRESSION()

        If MATCH(",") Then
            lengthVal = EXPRESSION()
        Else
            lengthVal = Len(S)
        End If

        Call EXPECT(")")

        STRINGFACTOR = Mid$(S, startPos, lengthVal)

        Exit Function

    End If

    '5/31/2026
    ' ----------------------------------------
    ' LEFT()
    ' ----------------------------------------
    If UCase$(TOK) = "LEFT" Or UCase$(TOK) = "LEFT$" Then
    
        Call GETSYM
        Call EXPECT("(")
    
        S = STRINGEXPR()
    
        Call EXPECT(",")
    
        n = EXPRESSION()
    
        Call EXPECT(")")
    
        If n < 0 Then n = 0
        If n > Len(S) Then n = Len(S)
    
        STRINGFACTOR = Left$(S, n)
    
        Exit Function
    
    End If
    
    ' ----------------------------------------
    ' RIGHT()
    ' ----------------------------------------
    If UCase$(TOK) = "RIGHT" Or UCase$(TOK) = "RIGHT$" Then
    
        Call GETSYM
        Call EXPECT("(")
    
        S = STRINGEXPR()
    
        Call EXPECT(",")
    
        n = EXPRESSION()
    
        Call EXPECT(")")
    
        If n < 0 Then n = 0
        If n > Len(S) Then n = Len(S)
    
        STRINGFACTOR = Right$(S, n)
    
        Exit Function
    
    End If

    ' ----------------------------------------
    ' UCASE()
    ' ----------------------------------------
    If UCase$(TOK) = "UCASE" Then
    
        Call GETSYM
        Call EXPECT("(")
    
        S = STRINGEXPR()
    
        Call EXPECT(")")
    
        STRINGFACTOR = UCase$(S)
    
        Exit Function
    
    End If
    
    ' ----------------------------------------
    ' LCASE()
    ' ----------------------------------------
    If UCase$(TOK) = "LCASE" Then
    
        Call GETSYM
        Call EXPECT("(")
    
        S = STRINGEXPR()
    
        Call EXPECT(")")
    
        STRINGFACTOR = LCase$(S)
    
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

    ' ----------------------------------------
    ' ENVIRON()
    ' ----------------------------------------
    If UCase$(TOK) = "ENVIRON$" Or UCase$(TOK) = "ENVIRON" Then
    
        Call GETSYM
        Call EXPECT("(")
    
        S = STRINGEXPR()
    
        Call EXPECT(")")
    
        STRINGFACTOR = Environ$(S)
    
        Exit Function
    
    End If

    ' ----------------------------------------
    ' REPLACE$()
    ' ----------------------------------------
    If UCase$(TOK) = "REPLACE" Or UCase$(TOK) = "REPLACE$" Then
    
        Dim SourceText As String
        Dim FindText As String
        Dim NewText As String
    
        Call GETSYM
        Call EXPECT("(")
    
        SourceText = STRINGEXPR()
    
        Call EXPECT(",")
    
        FindText = STRINGEXPR()
    
        Call EXPECT(",")
    
        NewText = STRINGEXPR()
    
        Call EXPECT(")")
    
        If Len(FindText) = 0 Then
    
            STRINGFACTOR = SourceText
    
        Else
    
            STRINGFACTOR = Replace(SourceText, FindText, NewText)
    
        End If
    
        Exit Function
    
    End If

    ' ----------------------------------------
    ' SYSVARS()
    ' ----------------------------------------
    If UCase$(TOK) = "SYSVARS" Then
    
        Call GETSYM
        Call EXPECT("(")
    
        S = STRINGEXPR()
    
        Call EXPECT(")")
        
        STRINGFACTOR = GetSysVarByName(S)
        
        Exit Function
    
    End If

    ' ----------------------------------------
    ' STR()
    ' ----------------------------------------
    If UCase$(TOK) = "STR" Then
    
        Call GETSYM
        Call EXPECT("(")

        n = EXPRESSION()
    
        Call EXPECT(")")

        STRINGFACTOR = Str(n)

        Exit Function
        
    End If


    ErrorSTRING = "STRINGFACTOR():EXPECTED STRING VALUE"
    Report ErrorSTRING, ThisFunction, LastFunction
    
    ERRORS = 1

End Function

Function BOOLEXPR() As Integer
    LastFunction = ThisFunction
    ThisFunction = "BOOLEXPR"

    Dim Op As String

    Dim LeftNum As Integer
    Dim RightNum As Integer

    Dim LeftStr As String
    Dim RightStr As String

    Dim IsStringExpr As Boolean

    ' ----------------------------------------
    ' Determine expression type
    ' ----------------------------------------
    '6/2/2026 - replaces the below with a better check. (broken)
'    IsStringExpr = IsStringExpressionStart(TOK)
'
'    If Not IsStringExpr Then
'        IsStringExpr = Not IsNumericExpressionStart(TOK)
'    End If
    '6/7/2026
' ----------------------------------------
' Determine expression type (FIXED SYMMETRIC)
' ----------------------------------------
Dim isString As Integer
Dim IsNumeric As Integer

isString = IsStringExpressionStart(TOK)
IsNumeric = IsNumericExpressionStart(TOK)

If isString Then

    ' string comparison path
    IsStringExpr = True
    
ElseIf IsNumeric Then

    ' numeric comparison path
    IsStringExpr = False
    
Else

    ErrorSTRING = "BOOLEXPR():UNABLE TO DETERMINE EXPRESSION TYPE"
    Report ErrorSTRING, ThisFunction, LastFunction
    ERRORS = 1
    Exit Function

End If
'-----------------------------------------------------------------
'    IsStringExpr = False
'
'    If TOKTYPE = TOK_STRING Then
'
'        IsStringExpr = True
'
'    ElseIf TOKTYPE = TOK_IDENT Then
'
'        If FindVariable(TOK) >= 0 Then
'
'            If Variables(FindVariable(TOK)).varType = 1 Then
'                IsStringExpr = True
'            End If
'
'        End If
'
'    End If

    ' ----------------------------------------
    ' String comparison
    ' ----------------------------------------
    If IsStringExpr Then

        LeftStr = STRINGEXPR()

        Op = TOK
        Call GETSYM

        RightStr = STRINGEXPR()

        Select Case Op

            Case "="
                BOOLEXPR = (LeftStr = RightStr)

            Case "<>"
                BOOLEXPR = (LeftStr <> RightStr)

            Case "<"
                BOOLEXPR = (LeftStr < RightStr)

            Case ">"
                BOOLEXPR = (LeftStr > RightStr)

            Case "<="
                BOOLEXPR = (LeftStr <= RightStr)

            Case ">="
                BOOLEXPR = (LeftStr >= RightStr)

            Case Else

                ErrorSTRING = "BOOLEXPR():INVALID STRING COMPARISON OPERATOR" + " -->" + Op + "<--"
                Report ErrorSTRING, ThisFunction, LastFunction

                ERRORS = 1

        End Select

        Exit Function

    End If

    ' ----------------------------------------
    ' Numeric comparison
    ' ----------------------------------------
    LeftNum = EXPRESSION()

    If TOK <> "=" And _
       TOK <> "<>" And _
       TOK <> "<" And _
       TOK <> ">" And _
       TOK <> "<=" And _
       TOK <> ">=" Then

        BOOLEXPR = LeftNum
        Exit Function

    End If

    Op = TOK
    Call GETSYM

    RightNum = EXPRESSION()

    Select Case Op

        Case "="
            BOOLEXPR = (LeftNum = RightNum)

        Case "<>"
            BOOLEXPR = (LeftNum <> RightNum)

        Case "!="
            BOOLEXPR = (LeftNum <> RightNum)
            
        Case "<"
            BOOLEXPR = (LeftNum < RightNum)

        Case ">"
            BOOLEXPR = (LeftNum > RightNum)

        Case "<="
            BOOLEXPR = (LeftNum <= RightNum)

        Case ">="
            BOOLEXPR = (LeftNum >= RightNum)

    End Select

End Function

'6/2/2026 - goes with IsStringExpressionStart, but for integers
Function IsNumericExpressionStart(ByVal Token As String) As Integer

    Dim fnIndex As Integer
    Dim varIndex As Integer
    Dim constIndex As Integer
    
    '6/3/2026
    constIndex = FindConst(Token)
    
    If constIndex >= 0 Then
    
        If Consts(constIndex).ValueType = 0 Then
    
            IsNumericExpressionStart = 1
            Exit Function
    
        End If
    
    End If
    
    'This section is a maybe...
    If TOK = "(" Then
        IsNumericExpressionStart = 1
        Exit Function
    End If

    If TOK = "-" Then
        IsNumericExpressionStart = 1
        Exit Function
    End If
    
    If TOKTYPE = TOK_NUMBER Then
        IsNumericExpressionStart = 1
        Exit Function
    End If

    varIndex = FindVariable(Token)

    If varIndex >= 0 Then

        If Variables(varIndex).varType = 0 Then
            IsNumericExpressionStart = 1
            Exit Function
        End If

    End If

    fnIndex = FindFunction(Token)

    If fnIndex >= 0 Then

        If Functions(fnIndex).ReturnType = 0 Then
            IsNumericExpressionStart = 1
            Exit Function
        End If

    End If

    Dim j As Integer
    
    For j = LBound(IntrinsicNumericFunctions) To UBound(IntrinsicNumericFunctions)
        If UCase$(Token) = UCase$(IntrinsicNumericFunctions(j)) Then
            IsNumericExpressionStart = 1
            Exit For
        End If
    Next j
    
'    Select Case UCase$(Token)
'
'        Case "ASC"
'            IsNumericExpressionStart = 1
'
'         Case "INSTR"
'            IsNumericExpressionStart = 1
'
'        Case "LEN"
'            IsNumericExpressionStart = 1
'
'        Case "EOF"
'            IsNumericExpressionStart = 1
'
'        Case "FREEFILE"
'            IsNumericExpressionStart = 1
'
'        Case "LBOUND"
'            IsNumericExpressionStart = 1
'
'        Case "UBOUND"
'            IsNumericExpressionStart = 1
'
'        Case "VAL"
'            IsNumericExpressionStart = 1
'
'    End Select

End Function

'6/2/2026
'resolving a glitch that requires A=Right(myString,1) and won't allow
'If Right(myString,1)
Function IsStringExpressionStart(ByVal Token As String) As Integer

    Dim fnIndex As Integer
    Dim varIndex As Integer
    Dim constIndex As Integer
    
    '6/3/2026 - Check for CONSTants
    constIndex = FindConst(Token)
    
    If constIndex >= 0 Then
        IsStringExpressionStart = (Consts(constIndex).ValueType = 1)
        Exit Function
    End If

'
    If TOKTYPE = TOK_STRING Then
        IsStringExpressionStart = 1
        Exit Function
    End If

    varIndex = FindVariable(Token)

    If varIndex >= 0 Then

        If Variables(varIndex).varType = 1 Then
            IsStringExpressionStart = 1
            Exit Function
        End If

    End If

    fnIndex = FindFunction(Token)

    If fnIndex >= 0 Then

        If Functions(fnIndex).ReturnType = 1 Then
            IsStringExpressionStart = 1
            Exit Function
        End If

    End If

    Dim j As Integer
    
    For j = LBound(IntrinsicStringFunctions) To UBound(IntrinsicStringFunctions)
        'If UCase$(Token) = IntrinsicStringFunctions(j) Then
        If UCase$(Token) = UCase$(IntrinsicStringFunctions(j)) Then
            IsStringExpressionStart = 1
            Exit For
        End If
    Next j
'    Select Case UCase$(Token)
'        Case "LCASE"
'            IsStringExpressionStart = 1
'
'        Case "UCASE"
'            IsStringExpressionStart = 1
'
'        Case "MID"
'            IsStringExpressionStart = 1
'
'        Case "LEFT"
'            IsStringExpressionStart = 1
'
'        Case "RIGHT"
'            IsStringExpressionStart = 1
'
'        Case "CHR"
'            IsStringExpressionStart = 1
'
'        Case "ENVIRON"
'            IsStringExpressionStart = 1
'
'        Case "STR"
'            IsStringExpressionStart = 1
'
'        Case "REPLACE"
'            IsStringExpressionStart = 1
'
'        Case "SYSVARS"
'            IsStringExpressionStart = 1
'
'        Case "DIREXISTS"
'            IsStringExpressionStart = 1
'
'        Case "FILEEXISTS"
'            IsStringExpressionStart = 1
'
'    End Select

End Function
