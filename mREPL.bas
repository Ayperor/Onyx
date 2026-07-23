Attribute VB_Name = "Program"
Option Explicit

Public Type LD_Args
    ShowBanner      As Boolean
    ShowHelp        As Boolean
    DebugMode       As Boolean
    
    Load            As Boolean
    Run             As Boolean

    OutFile         As String
    LogFile         As String
    Arg0            As String

    InputFile       As String
    ExtraArgs()     As String   'optional: store unused positional args
End Type

Dim myPath As String

'for Stop, and resume
Dim ProgramPaused As Boolean
Dim ResumeLine As Integer

Global LoadedFileName As String
Private ErrorSTRING As String

'6/1/2026
Sub InitMemory(ByVal Size As Long)

    If Size < 100 Then
        Size = 100
    End If
    
    MAX_LINES = Size

    ReDim PGM(MAX_LINES)

End Sub

Sub Main()
'Initialize_Debug_Console(True): True uses the debugging console
'Initialize_Debug_Console(False): Runs the command prompt.


'6/1/2026
InitMemory 3000
InitIntrinsics
InitHelp

'5/25/2026
    myPath = CurDir$
    
    Call AddToSysVars("CurDir", CurDir$)
    Call AddToSysVars("AppPath", App.Path)
    Call AddToSysVars("Command", Command$)
    
    LastFunction = ThisFunction
    ThisFunction = "Main"

    Dim args As LD_Args
    args = ParseArgs()

    If args.ShowHelp Then
        'ShowHelpScreen
        Exit Sub
    End If



'
    '5/14/2026
    CurrentFunction = -1
    InFunctionScope = 0
    
    DQ = Chr(34)
    '5/26/2026
    'Nothing console related can happen before Initialize_Debug_Console(true/false) as this is
    'where either the debugconsole or the windows console is initiated.
    '
    'Very Important! If we're running inside the IDE we don't want the real console so we auto
    'set DebugMode = true and not allow it to be overridden.
    '5/28/2026
    If App.LogMode = 0 Then     ' Running inside VB6 IDE
        DebugMode = True
    Else
        'Here DebugMode can be an option.  I don't have any of this fancy shit wired yet, but
        'that's where it's going.
    End If
    
    Call Initialize_Debug_Console(True)
    DebugConsole.USER_Debug_Clear
    'testing
        DebugConsole.SetDebug False
    Call InitVariableSystem  ' Initialize the new variable system
        DebugConsole.SetDebug True
    COLOR 3, 0
    PRINTNL App.EXEName + " Version: " + Str$(App.Major) & "." + Str$(App.Minor) + "." + Str$(App.Revision)
    COLOR 7, 0
        
    PRINTNL App.FileDescription
    'Make sure the file name is quoted, then run/or just load depending on options.
    If args.InputFile <> "" Then
    
        If Left(args.InputFile, 1) <> Chr(34) Then
            args.InputFile = Chr(34) & args.InputFile
        End If
        If Right(args.InputFile, 1) <> Chr(34) Then
            args.InputFile = args.InputFile & Chr(34)
        End If
    
        'CompileFile args.InputFile, args
        If args.Run = True Then
            PGM(0) = "CHAIN " & args.InputFile
        Else
            PGM(0) = "LOAD " & args.InputFile
        End If
        
        Call INITGETSYM(0)
        Call DoCMD
'    Else
'        StartREPL args
    End If

    
    Do
        ERRORS = 0
        LINE_INPUT "READY> ;", PGM(0)

        If PGM(0) <> "" Then
            Call INITGETSYM(0)
            'Debug.Print TokTypeToName(TOKTYPE)
            If TOKTYPE = TOK_NUMBER Then 'If IsDigit(Left(TOK, 1))
                Call VALIDLINENUM
                PGM(NUM) = Mid$(PGM(0), TEXTP, Len(PGM(0)) - TEXTP + 1)
            Else
                Call DoCMD
            End If
        End If
    Loop
End Sub

Sub DoCMD()
    LastFunction = ThisFunction
    ThisFunction = "DoCMD"
'
'I can use Dbg to interogate any command.  DoCMD is the start of each command.
'Dbg sits in the modSupport.bas
'
'Syntax: Dbg s1, s2, s3
'

AGAIN:

    If ERRORS <> 0 Then Exit Sub

    While TOK = ""

        If CURLINE = 0 Or CURLINE >= (MAX_LINES - 1) Then 'we need to add current line has not been consumed.
            Exit Sub
        End If

        Call INITGETSYM(CURLINE + 1)

    Wend

    'Dbg "Line:" + Str$(CURLINE), "TOK:" + TOK
    'Debug.Print "Line:" + Str$(CURLINE) + " TOK:" + TOK + " Text POS:" + Str$(TEXTP) + " The Line:" + THELIN
    Call EXECSTMT

    If ERRORS <> 0 Then Exit Sub

    GoTo AGAIN

End Sub

'5/16/2026 - Replaced DoCMD with EXECSTMT and new DOCMD
Sub EXECSTMT()
    LastFunction = ThisFunction
    ThisFunction = "EXECSTMT"
'
'Statements Still Missing:
'
'   rmdir oldDir
'   mkdir newDir
'   name File As NewFile
'
'Also... would like to add... Timer() function...
'StartTime = TIMER()
'PAUSE 500
'Print Timer() - StartTime

    Dim I As Integer

    If ERRORS <> 0 Then Exit Sub

    If MATCH("CONST") Then
    
        ' CONST declarations are handled by PREPROCESSPROGRAM
        SkipToEOL
        Exit Sub
    
    End If

    If MATCH("CLS") Then
        CLS
        Exit Sub
    End If

    If MATCH("END") Then
        If MATCH("IF") Then
            Call ENDIFSTMT
            Exit Sub
        End If
        'Else its just an END statement
        Exit Sub
    End If

    If MATCH("STOP") Then
        ProgramPaused = True
        ResumeLine = CURLINE + 1   ' next line after STOP
        PRINTNL "PROGRAM SUSPENDED, TYPE RESUME <LINENUMBER> OR just RESUME"
        Exit Sub
    End If
    
    If MATCH("RESUME") Then
    
        If TOKTYPE = TOK_NUMBER Then
            Call GOTOSTMT
            Exit Sub
        End If
    
        ' no argument ? continue after STOP
        If ProgramPaused Then
            CURLINE = ResumeLine
            Call INITGETSYM(CURLINE)
            ProgramPaused = False
            Exit Sub
        End If
    
        PRINTNL "NOTHING TO RESUME"
        Exit Sub
    
    End If

    If MATCH("NEW") Then
        LoadedFileName = ""
        Call CLEARVariables
        Call CLEARFUNCTIONS
        InFunctionScope = 0
        For I = 1 To (MAX_LINES - 1)
            PGM(I) = ""
        Next I
        Exit Sub
    End If

    If MATCH("CLEAR") Then
        Call CLEARSTMT
        Exit Sub
    End If

    If MATCH("SYSVARS") Then
        Call SYSVARSSTMT
        Exit Sub
    End If

    If MATCH("QUIT") Or MATCH("SYSTEM") Then
        QUIT    'Closes the consol window then ends.
    End If

    If MATCH("LIST") Then
        Call LISTSTMT
        Exit Sub
    End If

'5/14/2026
    If MATCH("RUN") Then
        Call CLEARFUNCTIONS
        Call CLEARVariables

        ' rebuild function table
        FuncCount = 0

        Call PREPROCESSPROGRAM

        If ERRORS <> 0 Then
            Exit Sub
        End If

        Call INITGETSYM(1)
        Exit Sub
    End If

    If MATCH("EDIT") Then
        'LoadDoc(filename As String)
        Call EDITSTMT
        Exit Sub
    End If

    If MATCH("LOCATE") Then
        Call LOCATESTMT
        Exit Sub
    End If

    If MATCH("ENVIRON") Then
        Call ENVIRONSTMT
        Exit Sub
    
    End If

    If MATCH("COLOR") Then
        Call COLORSTMT
        Exit Sub
    End If

    If MATCH("GOTO") Then
        Call GOTOSTMT
        Exit Sub
    End If

    If MATCH("IF") Then
        Call IFSTMT
        Exit Sub
    End If

    If MATCH("ELSE") Then
        Call ELSESTMT
        Exit Sub
    End If

    If MATCH("INPUT") Then
        Call INPUTSTMT
        Exit Sub
    End If

    If MATCH("LINE") Then
        If MATCH("INPUT") Then
            If TOK = "#" Then
                Call LINEINPUTSTMT
            Else
                Call INPUTSTMT
            End If
        End If
        Exit Sub
    End If

    If MATCH("OPEN") Then
        Call OPENSTMT
        Exit Sub
    End If

    If MATCH("CLOSE") Then
        Call CLOSESTMT
        Exit Sub
    End If

    If MATCH("PRINT") Then
        Call PRINTSTMT
        Exit Sub
    End If

    If MATCH("REM") Then
        Call SkipToEOL          'REM has a bug I will need to address later.
        Exit Sub
    End If

    If MATCH("DIM") Then
        Call DIMSTMT
        Exit Sub
    End If

'6/3/2026
    If MATCH("TYPE") Then
        Call TYPESTMT
        Exit Sub
    End If

    If MATCH("DUMPVARS") Then
        Call DumpState
        Exit Sub
    End If

    If MATCH("LOCAL") Then
    
        If InFunctionScope = 0 Then
            ErrorSTRING = "EXECSTMT():LOCAL ONLY VALID INSIDE FUNCTION"
            Report ErrorSTRING, ThisFunction, LastFunction
            ERRORS = 1
            Exit Sub
        End If
    
        Call DIMSTMT_LOCAL
        Exit Sub
    End If

    If MATCH("GOSUB") Then
        Call GOSUBSTMT
        Exit Sub
    End If

    If MATCH("RETURN") Then
        Call RETURNSTMT
        Exit Sub
    End If

    If MATCH("FOR") Then
        Call FORSTMT
        Exit Sub
    End If

    If MATCH("NEXT") Then
        Call NEXTSTMT
        Exit Sub
    End If

'5/14/2026 - skip function body during execution
    If MATCH("DEF") Then

        If MATCH("FN") Or MATCH("SUB") Then

            ' skip function body during execution
            Do While CURLINE <= (MAX_LINES - 1)

                If TOK = "" Then

                    Call INITGETSYM(CURLINE + 1)

                Else

                    If MATCH("END") Then

                        If MATCH("FN") Then
                            Exit Sub
                        ElseIf MATCH("SUB") Then
                            Exit Sub
                        End If

                    End If

                    Call SkipToEOL

                End If

            Loop

        End If

    End If

    'DEBUG PRINT "WHATEVER" OR Debug Trace On/off sets DEBUGTRACE = True
    If MATCH("DEBUG") Then
        If MATCH("PRINT") Then
            Call DEBUGPRINTSTMT
        End If
        If MATCH("TRACE") Then
            Call TraceSTMT
        End If
        Exit Sub
    End If

    If MATCH("FILES") Then
        Call FILESSTMT
        Exit Sub
    End If
    
    If MATCH("CHDIR") Then
        CHDIRSTMT
        Exit Sub
    End If

    If MATCH("SHELL") Then
        SHELLSTMT
        Exit Sub
    End If
    
    If MATCH("EXIT") Then

        If MATCH("FOR") Then
            Call EXITFORSTMT
            Exit Sub
        Else
            QUIT
        End If

        ErrorSTRING = "EXECSTMT():EXPECTED FOR AFTER EXIT"
        Report ErrorSTRING, ThisFunction, LastFunction
        ERRORS = 1
        Exit Sub

    End If

    If MATCH("LOAD") Then                                   'Loads a program into memory.
        Call CLEARFUNCTIONS
        Call CLEARVariables

        LoadFile
        Exit Sub

    End If

    If MATCH("CHAIN") Then                                  'UnTested, but this calls the next program without clearing variables

        Call LoadFile                                       'thus the values set can be manipulated by the next program.
        Call INITGETSYM(1)

        Exit Sub

    End If

    If MATCH("SAVE") Then                                   'Saves a program to disk
        Call SaveFile
        Exit Sub
    End If

    If MATCH("HELP") Then                                   'Guess
        Call HELPSTMT
        Exit Sub
    End If
    
    If TOKTYPE = TOK_IDENT Then
        Dim fnIndex As Integer
        
        If PeekToken() = "=" Then
            Call IDSTMT
            Exit Sub
        End If
    
        fnIndex = FindFunction(TOK)
    
        If fnIndex >= 0 Then
            '5/31/2026
            If Functions(fnIndex).ReturnType = -1 Then
                CallSubFunction (fnIndex)
            ElseIf Functions(fnIndex).ReturnType = 1 Then
                CallStringFunction fnIndex
            Else
                CallintFunction fnIndex
            End If

            '5/21/2026 - This will become a problem if we eventually move to embedded functions.
            If TOK <> "" Then Call SkipToEOL
    
            Exit Sub
    
        End If
    
        Call IDSTMT
        Exit Sub
    
    End If
    
    PRINTNL ("UNKNOWN TOKEN " + "(" + TOK + ")" + " AT LINE " + CStr(CURLINE))

End Sub

Sub VALIDLINENUM()
    LastFunction = ThisFunction
    ThisFunction = "VALIDATENUM"
    
    If NUM > 0 And NUM <= (MAX_LINES - 1) Then
        Exit Sub
    End If

    ErrorSTRING = ("LINE NUMBER OUT OF RANGE")
    Report ErrorSTRING, ThisFunction, LastFunction
    ERRORS = 1
End Sub

'5/22/2026 - New liststmt can call cat if given an argument.
Sub LISTSTMT()
    LastFunction = ThisFunction
    ThisFunction = "LISTSTMT"
    
            If TOK = "" Then
                Dim I As Integer
                For I = 1 To (MAX_LINES - 1)
                    If PGM(I) <> "" Then
                        PRINTNL (CStr(I) + " " + PGM(I))
                    End If
                Next I
            Else
    
            ' -------------------------------------------------
            ' String expressions
            ' -------------------------------------------------
            If TOKTYPE = TOK_STRING Or _
               UCase$(TOK) = "MID" Or _
               UCase$(TOK) = "CHR" Then
    
                DebugConsole.CAT STRINGEXPR() '& ";"
    
            ' -------------------------------------------------
            ' Declared STRING variables / arrays
            ' -------------------------------------------------
            ElseIf FindVariable(TOK) >= 0 Then
    
                Dim varIndex As Integer
    
                varIndex = FindVariable(TOK)
    
                If Variables(varIndex).varType = 1 Then
    
                    DebugConsole.CAT STRINGEXPR() '& ";"
    
                Else
    
                    DebugConsole.CAT CStr(EXPRESSION()) '& ";"
    
                End If
            End If
        End If
End Sub

'5/23/2026
Sub LoadFile()
    LastFunction = ThisFunction
    ThisFunction = "LoadFile"
    
    Dim hAsNums As Integer
    Dim f As String
    Dim I As Integer
    Dim L As Integer
    
    'Runs a *New
'    Call Clearvariables ' clear program

    For I = 1 To (MAX_LINES - 1)
        PGM(I) = ""
    Next I

    ' ----------------------------------------
    ' Parse filename as STRING expression
    ' ----------------------------------------
    If TOK = "" And LoadedFileName = "" Then
        PRINTNL "Syntax: LOAD ""filename"""
        Exit Sub
    ElseIf TOK = "" Then
        f = LoadedFileName
    Else
        f = STRINGEXPR()
    End If

    

    If f = "" Then
        If LoadedFileName <> "" Then
            f = LoadedFileName
        Else
            PRINTNL ("Syntax: LOAD " + Chr(34) + "<filename>" + Chr(34))
            Exit Sub
        End If
    End If

    'If the extension is not included, append it and use it.
    If InStr(UCase$(f), ".BAS") = 0 Then
        f = f + ".BAS"
    End If

    If FileExists(f) Then
        LoadedFileName = f
        Call AddToSysVars("LoadedFileName", LoadedFileName)
        L = FreeFile()
        Open f For Input As #L
    Else
        PRINTNL ("File does not exist")
        Exit Sub
    End If

    I = 0

    While Not EOF(1)

        Line Input #L, PGM(0)

        If PGM(0) <> "" Then

            PGM(0) = LTrim$(PGM(0))

            If hAsNums = 0 Then

                If Left$(PGM(0), 1) >= "0" And _
                   Left$(PGM(0), 1) <= "9" Then

                    hAsNums = 1

                Else

                    'Add the number in multiples of 10
                    I = I + 1
                    PGM(0) = Str$(I * 10) + " " + PGM(0)

                End If

            End If

            Call INITGETSYM(0)

            'This only works for lines in a file that has numbers...
            'you can include a line without a number
            'and it will be executed immediately.
            'RUN as a last line will run the program after it's loaded.

            'Debug.Print TokTypeToName(TOKTYPE)

            If TOKTYPE = TOK_NUMBER Then

                Call VALIDLINENUM

                PGM(NUM) = Mid$(PGM(0), TEXTP, Len(PGM(0)) - TEXTP + 1)

                Consola.CodePrint CStr(NUM), PGM(NUM), ""

            Else

                DoCMD

            End If

            PGM(0) = ""

        End If

    Wend

    TOK = ""

    Close #L

    PRINTNL ""
    PRINTNL ("Load Success")
    PRINTNL ""

End Sub

Sub SaveFile()
    LastFunction = ThisFunction
    ThisFunction = "SaveFile"
    
    Dim f As String
    Dim L As Integer
    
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
    
        PRINTNL "Syntax: SAVE " + Chr(34) + "filename" + Chr(34)
        Exit Sub
    
    End If
    
    If f = "" Then
        PRINTNL "Syntax: SAVE " + Chr(34) + "filename" + Chr(34)
        Exit Sub
    End If
    
    'If the extension is not included, append it and use it.
    If InStr(UCase$(f), ".BAS") = 0 Then
        f = f + ".bas"
    End If
    
    LoadedFileName = f
    Call AddToSysVars("LoadedFileName", LoadedFileName)
    
    L = FreeFile()
    Open f For Output As #L

    Dim I As Integer
    For I = 1 To (MAX_LINES - 1)
        If PGM(I) <> "" Then
            Print #L, LTrim$(Str$(I)) + " " + PGM(I)
        End If
    Next I
    Close #L
    
    PRINTNL ""
    PRINTNL (f + " Saved !")
    PRINTNL ""
End Sub

Public Function ParseArgs() As LD_Args
    Dim result As LD_Args
    Dim sArgV(0 To 50) As String
    Dim iArgC As Integer
    Dim L As Integer, j As Integer
    Dim ch As String, word As String
    Dim Quotes As Integer
    Dim lch As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    '-----------------------------------------
    ' Tokenize the command line (your original logic)
    '-----------------------------------------
    L = Len(Command)
    j = 1
    iArgC = 1

    Do While j <= L
        ch = Mid$(Command, j, 1)

        If ch = Chr$(34) Then
            If Quotes = 0 Then
                Quotes = 1
                ch = ""
            Else
                Quotes = 0
                ch = ""
            End If
        End If

        If ch = " " And lch = " " And Quotes = 0 Then
            ch = ""
        End If

        If ch = " " And Quotes = 0 Then
            sArgV(iArgC) = word
            iArgC = iArgC + 1
            word = ""
        Else
            word = word & ch
        End If

        lch = ch
        j = j + 1
    Loop

    If word <> "" Then
        sArgV(iArgC) = word
    Else
        iArgC = iArgC - 1
    End If

    sArgV(0) = App.Path & "\" & App.EXEName & ".exe"
    result.Arg0 = sArgV(0)
    '-----------------------------------------
    ' Parse switches and positional arguments
    '-----------------------------------------
    j = 1
    Do While j <= iArgC

        Dim arg As String
        arg = sArgV(j)

        '-----------------------------------------
        ' Switch?
        '-----------------------------------------
        If Left$(arg, 1) = "-" Or Left$(arg, 1) = "/" Then

            Dim rawSwitch As String
            rawSwitch = Right$(arg, Len(arg) - 1)

            ' Split on = or :
            Dim optName As String
            Dim optValue As String
            Dim pos As Long

            pos = InStr(rawSwitch, "=")
            If pos = 0 Then pos = InStr(rawSwitch, ":")

            If pos > 0 Then
                optName = Left$(rawSwitch, pos - 1)
                optValue = Mid$(rawSwitch, pos + 1)
            Else
                optName = rawSwitch
                optValue = ""
            End If

            Select Case LCase$(optName)

                Case "b", "banner"
                    result.ShowBanner = True

                Case "h", "help"
                    result.ShowHelp = True

                Case "d", "debug"
                    result.DebugMode = True

'                Case "emit-c"
'                    result.EmitC = True
'
'                Case "emit-ast"
'                    result.EmitAST = True

                Case "l", "load"
                    result.Load = True

                Case "r", "run"
                    result.Run = True

'                Case "log"
'                    If optValue <> "" Then
'                        result.LogFile = optValue
'                    Else
'                        result.LogFile = Environ$("TEMP") & "\S6_tmp.log"
'                    End If

'                Case "out"
'                    If optValue <> "" Then
'                        result.OutFile = optValue
'                    Else
'                        result.OutFile = sArgV(J + 1)
'                        J = J + 1
'                    End If

'                Case "contains"
'                    result.ContainsText = sArgV(J + 1)
'                    J = J + 1

                Case Else
                    ' Unknown switch — ignore or store
            End Select

        '-----------------------------------------
        ' Positional argument
        '-----------------------------------------
        Else
            If result.InputFile = "" Then
                result.InputFile = arg
            Else
                ' store extra args if needed
            End If
        End If

        j = j + 1
    Loop

    ParseArgs = result
End Function

Sub CLEARSTMT()

    Dim NewSize As Long

    NewSize = EXPRESSION()

    If NewSize < 100 Then NewSize = 100

    MAX_LINES = NewSize

    ReDim PGM(MAX_LINES)

End Sub

