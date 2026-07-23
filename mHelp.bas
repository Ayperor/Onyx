Attribute VB_Name = "mHelp"
'6/2/2026 - Onyx has gone through extensive changes since the idea of adding
'to Intrprtr became a thing.
'
'The Console is the debugConsole laConsola.
'
'This is a new feature being added just after I add . notation into the language
'This is the Help Statement, which will keep a complete list of statements and
'functions.
'
'Syntax: Help <functon or statement>
'
'I'll either do this feature using HelpInfo, or perhaps a select case.
'
'
'
'
'
'new help idea
Type HelpEntry
    Keyword As String
    Summary As String
    Detail As String
End Type

Dim HelpData(1 To 100) As HelpEntry
Dim HelpCount As Integer

Sub InitHelp()

    HelpCount = 0


    ' --- CHR ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "CHR"
    HelpData(HelpCount).Summary = "CHR     - Returns character for ASCII code."
    HelpData(HelpCount).Detail = _
        "CHR(n) returns the character for ASCII code n." & vbCrLf & _
        "Example: A$ = CHR(65)"

    ' --- DEF FN ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "DEF FN"
    HelpData(HelpCount).Summary = "DEF FN  - Defines a function that returns a value."
    
    HelpData(HelpCount).Detail = _
        "DEF FN FunctionName(arg1, arg2, ...) AS type" & vbCrLf & _
        "Begins a function definition. Functions return a value by assigning to" & vbCrLf & _
        "the function's own name inside the function body." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    DEF FN AddTwo(n AS INT) AS INT" & vbCrLf & _
        "        AddTwo = n + 2" & vbCrLf & _
        "    END FN" & vbCrLf & vbCrLf & _
        "result = AddTwo(5)   ' returns 7"
    
    ' --- END FN ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "END FN"
    HelpData(HelpCount).Summary = "END FN  - Ends a function definition."
    
    HelpData(HelpCount).Detail = _
        "Marks the end of a function created with DEF FN." & vbCrLf & _
        "All functions must end with END FN." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    DEF FN Square(x AS INT) AS INT" & vbCrLf & _
        "        Square = x * x" & vbCrLf & _
        "    END FN"
    
    ' --- DEF SUB ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "DEF SUB"
    HelpData(HelpCount).Summary = "DEF SUB - Defines a subroutine that performs actions but returns no value."
    
    HelpData(HelpCount).Detail = _
        "DEF SUB SubName(arg1, arg2, ...)" & vbCrLf & _
        "Begins a subroutine definition. Subs do not return a value. They are" & vbCrLf & _
        "called for their side effects (printing, modifying variables, etc.)." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    DEF SUB ShowMessage(msg$)" & vbCrLf & _
        "        PRINT msg$" & vbCrLf & _
        "    END SUB" & vbCrLf & vbCrLf & _
        "Call example:" & vbCrLf & _
        "    ShowMessage(""Hello!"")"
    
    ' --- END SUB ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "END SUB"
    HelpData(HelpCount).Summary = "END SUB - Ends a subroutine definition."
    
    HelpData(HelpCount).Detail = _
        "Marks the end of a subroutine created with DEF SUB." & vbCrLf & _
        "All subroutines must end with END SUB." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    DEF SUB LogNumber(n AS INT)" & vbCrLf & _
        "        PRINT ""Value:"", n" & vbCrLf & _
        "    END SUB"
    
    ' --- COLOR ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "COLOR"
    HelpData(HelpCount).Summary = "COLOR   - Sets the foreground and background text colors."
    
    HelpData(HelpCount).Detail = _
        "COLOR fg[, bg] sets the text color. fg is the foreground color, bg is" & vbCrLf & _
        "optional background color. Colors follow the console's color table." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    COLOR 14          ' Yellow text" & vbCrLf & _
        "    COLOR 15, 1       ' White text on blue background"
    
    ' --- LOCATE ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "LOCATE"
    HelpData(HelpCount).Summary = "LOCATE  - Moves the text cursor to a screen position."
    
    HelpData(HelpCount).Detail = _
        "LOCATE row, col moves the cursor to the specified row and column." & vbCrLf & _
        "Rows and columns begin at 1." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    LOCATE 5, 10" & vbCrLf & _
        "    PRINT ""Hello!"""
    
    ' --- MID ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "MID"
    HelpData(HelpCount).Summary = "MID    - Returns a substring from a string."
    
    HelpData(HelpCount).Detail = _
        "MID(text$, start[, length]) returns part of a string. start begins at 1." & vbCrLf & _
        "If length is omitted, returns the rest of the string." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    A$ = ""HELLO""" & vbCrLf & _
        "    B$ = MID(A$, 2, 3)   ' ""ELL""" & vbCrLf & _
        "    C$ = MID(A$, 4)      ' ""LO"""
    
    ' --- LEFT ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "LEFT"
    HelpData(HelpCount).Summary = "LEFT   - Returns the leftmost characters of a string."
    
    HelpData(HelpCount).Detail = _
        "LEFT(text$, count) returns the first count characters of text$." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    A$ = LEFT(""HELLO"", 2)   ' ""HE"""
    
    ' --- RIGHT ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "RIGHT"
    HelpData(HelpCount).Summary = "RIGHT  - Returns the rightmost characters of a string."
    
    HelpData(HelpCount).Detail = _
        "RIGHT(text$, count) returns the last count characters of text$." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    A$ = RIGHT(""HELLO"", 3)   ' ""LLO"""
    
    ' --- LEN ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "LEN"
    HelpData(HelpCount).Summary = "LEN     - Returns the length of a string."
    
    HelpData(HelpCount).Detail = _
        "LEN(text$) returns the number of characters in the string." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    A = LEN(""HELLO"")   ' 5"
    
    ' --- ASC ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "ASC"
    HelpData(HelpCount).Summary = "ASC     - Returns ASCII code of first character."
    
    HelpData(HelpCount).Detail = _
        "ASC(text$) returns the ASCII code of the first character in text$." & vbCrLf & _
        "If the string is empty, ASC returns 0." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    A = ASC(""A"")   ' 65"
    
    ' --- IF (Single-Line) ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "IF"
    HelpData(HelpCount).Summary = "IF      - Single-line conditional execution."
    
    HelpData(HelpCount).Detail = _
        "Single-line IF executes a statement or jumps to a line when the" & vbCrLf & _
        "condition is true." & vbCrLf & vbCrLf & _
        "Forms:" & vbCrLf & _
        "  • IF condition THEN statement" & vbCrLf & _
        "  • IF condition THEN linenumber" & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "  IF A = 5 THEN PRINT ""A is five""" & vbCrLf & _
        "  IF B <> """" THEN CHAIN B" & vbCrLf & _
        "  IF X > 10 THEN X = X - 1" & vbCrLf & _
        "  IF FLAG = 0 THEN 1000" & vbCrLf & vbCrLf & _
        "Notes:" & vbCrLf & _
        "  • Line-number form performs an automatic GOTO." & vbCrLf & _
        "  • Single-line IF cannot contain ELSE." & vbCrLf & _
        "  • Any valid statement may follow THEN." & vbCrLf & vbCrLf & _
        "For multi-line IF/ELSE/END IF, enter: HELP MULTILINE IF"
    
    ' --- MULTILINE IF ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "MULTILINE IF"
    HelpData(HelpCount).Summary = "MULTILINE IF - Multi-line IF / ELSE / END IF structure."
    
    HelpData(HelpCount).Detail = _
        "Multi-line IF allows multiple statements to run when a condition is" & vbCrLf & _
        "true. ELSE is optional. END IF is required." & vbCrLf & vbCrLf & _
        "Syntax:" & vbCrLf & _
        "  IF condition THEN" & vbCrLf & _
        "      statements..." & vbCrLf & _
        "  ELSE" & vbCrLf & _
        "      statements..." & vbCrLf & _
        "  END IF" & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "  IF A > 10 THEN" & vbCrLf & _
        "      PRINT ""Large""" & vbCrLf & _
        "  ELSE" & vbCrLf & _
        "      PRINT ""Small""" & vbCrLf & _
        "  END IF" & vbCrLf & vbCrLf & _
        "Notes:" & vbCrLf & _
        "  • ELSE is optional." & vbCrLf & _
        "  • END IF is required." & vbCrLf & _
        "  • Block IF may appear inside SUBs, FNs, loops, etc." & vbCrLf & vbCrLf & _
        "For single-line IF syntax, enter: HELP IF"
    
    ' --- INPUT ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "INPUT"
    HelpData(HelpCount).Summary = "INPUT   - Reads user input (QB-style syntax)."
    
    HelpData(HelpCount).Detail = _
        "INPUT prompt$, variable" & vbCrLf & _
        "Displays a prompt and waits for the user to type a value. INPUT reads" & vbCrLf & _
        "numbers or strings depending on the variable type." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    INPUT ""Enter age: "", A%" & vbCrLf & _
        "    INPUT ""Name?"", N$" & vbCrLf & _
        "    INPUT X   ' No prompt"
    
    ' --- GOTO ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "GOTO"
    HelpData(HelpCount).Summary = "GOTO    - Jumps to a line number."
    
    HelpData(HelpCount).Detail = _
        "GOTO linenumber transfers execution to the specified line." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    IF A = 5 THEN GOTO 200" & vbCrLf & _
        "    GOTO 1000"
    
    ' --- GOSUB ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "GOSUB"
    HelpData(HelpCount).Summary = "GOSUB   - Calls a subroutine at a line number."
    
    HelpData(HelpCount).Detail = _
        "GOSUB linenumber jumps to a subroutine. Execution must return using" & vbCrLf & _
        "RETURN. GOSUB supports nested calls." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    GOSUB 500" & vbCrLf & _
        "    PRINT ""Done""" & vbCrLf & _
        "    END" & vbCrLf & _
        "500 PRINT ""Inside subroutine""" & vbCrLf & _
        "    RETURN"
    
    ' --- RETURN ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "RETURN"
    HelpData(HelpCount).Summary = "RETURN  - Returns from a GOSUB subroutine."
    
    HelpData(HelpCount).Detail = _
        "RETURN sends execution back to the statement after the most recent GOSUB." & vbCrLf & _
        "RETURN without a matching GOSUB is an error." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    GOSUB 100" & vbCrLf & _
        "    END" & vbCrLf & _
        "100 PRINT ""Hello from subroutine""" & vbCrLf & _
        "    RETURN"
    
    ' --- FOR / NEXT ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "FOR"
    HelpData(HelpCount).Summary = "FOR     - Loop structure with NEXT, STEP, and EXIT FOR."
    
    HelpData(HelpCount).Detail = _
        "FOR variable = start TO end [STEP value]" & vbCrLf & _
        "Creates a counted loop. STEP defaults to 1. Loops may be nested." & vbCrLf & vbCrLf & _
        "NEXT [variable]" & vbCrLf & _
        "Ends the loop and increments the counter." & vbCrLf & vbCrLf & _
        "EXIT FOR" & vbCrLf & _
        "Immediately leaves the loop." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    FOR I = 1 TO 10" & vbCrLf & _
        "        PRINT I" & vbCrLf & _
        "        IF I = 5 THEN EXIT FOR" & vbCrLf & _
        "    NEXT I" & vbCrLf & vbCrLf & _
        "Example with STEP:" & vbCrLf & _
        "    FOR X = 10 TO 0 STEP -1" & vbCrLf & _
        "        PRINT X" & vbCrLf & _
        "    NEXT"
    
    ' --- STOP ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "STOP"
    HelpData(HelpCount).Summary = "STOP    - Halts program execution immediately."
    
    HelpData(HelpCount).Detail = _
        "STOP ends program execution. Unlike END, STOP is intended for debugging" & vbCrLf & _
        "or emergency termination." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    IF ERRORFLAG THEN STOP"
    
    ' --- RESUME ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "RESUME"
    HelpData(HelpCount).Summary = "RESUME  - Resumes execution at a line number."
    
    HelpData(HelpCount).Detail = _
        "RESUME linenumber continues execution at the specified line. Typically" & vbCrLf & _
        "used after error handling or manual flow control." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    RESUME 100"
    
    ' --- CHAIN ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "CHAIN"
    HelpData(HelpCount).Summary = "CHAIN   - Loads and runs another program file."
    
    HelpData(HelpCount).Detail = _
        "CHAIN filename$ loads another program and begins execution. The current" & vbCrLf & _
        "program is discarded." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    CHAIN ""MENU.BAS""" & vbCrLf & _
        "    IF B<>"""" THEN CHAIN B"
    
    ' --- DIM ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "DIM"
    HelpData(HelpCount).Summary = "DIM     - Declares a variable or array."
    
    HelpData(HelpCount).Detail = _
        "DIM name AS type" & vbCrLf & _
        "DIM name%   (integer shorthand)" & vbCrLf & vbCrLf & _
        "Arrays:" & vbCrLf & _
        "    DIM A(10) AS INTEGER" & vbCrLf & _
        "    DIM S$(5)" & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    DIM Count AS INTEGER" & vbCrLf & _
        "    DIM Name$" & vbCrLf & _
        "    DIM Scores(100) AS INTEGER"
    
    ' --- LOCAL ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "LOCAL"
    HelpData(HelpCount).Summary = "LOCAL   - Declares a variable local to a SUB or FN."
    
    HelpData(HelpCount).Detail = _
        "LOCAL works like DIM but the variable exists only inside the current" & vbCrLf & _
        "DEF SUB or DEF FN block." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    DEF SUB Test()" & vbCrLf & _
        "        LOCAL A AS INTEGER" & vbCrLf & _
        "        A = 5" & vbCrLf & _
        "    END SUB"
    
    ' --- REM / ' ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "REM"
    HelpData(HelpCount).Summary = "REM     - Comment. ' is also supported."
    
    HelpData(HelpCount).Detail = _
        "REM text   creates a comment." & vbCrLf & _
        "' text    is a shorthand comment." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    REM This is a comment" & vbCrLf & _
        "    ' This is also a comment"
    
    ' --- END ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "END"
    HelpData(HelpCount).Summary = "END     - Ends program execution."
    
    HelpData(HelpCount).Detail = _
        "END stops the program immediately. No further statements are executed." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    IF DONE THEN END"
    
    ' --- PAUSE ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "PAUSE"
    HelpData(HelpCount).Summary = "PAUSE   - Waits for user to press ENTER."
    
    HelpData(HelpCount).Detail = _
        "PAUSE displays ""Press ENTER to continue"" and waits for input." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    PRINT ""Processing...""" & vbCrLf & _
        "    PAUSE"
    
    ' --- DEBUG TRACE ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "DEBUG TRACE"
    HelpData(HelpCount).Summary = "DEBUG TRACE - Toggles execution tracing on/off."
    
    HelpData(HelpCount).Detail = _
        "DEBUG TRACE toggles the trace system. When enabled, each executed line" & vbCrLf & _
        "is printed to the debug window." & vbCrLf & vbCrLf & _
        "Calling DEBUG TRACE with no argument prints the current status." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    DEBUG TRACE      ' toggles" & vbCrLf & _
        "    DEBUG TRACE      ' toggles again"
    
    ' --- DEBUG PRINT ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "DEBUG PRINT"
    HelpData(HelpCount).Summary = "DEBUG PRINT - Prints text to the debug window."
    
    HelpData(HelpCount).Detail = _
        "DEBUG PRINT outputs text or values to the debug window without affecting" & vbCrLf & _
        "normal program output." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    DEBUG PRINT ""Value of A = ""; A"
    
    ' --- EDIT ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "EDIT"
    HelpData(HelpCount).Summary = "EDIT    - Opens a file in the editor."
    
    HelpData(HelpCount).Detail = _
        "EDIT ""filename"" loads the file into the editor. If no filename is" & vbCrLf & _
        "provided, the currently loaded program is opened." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    EDIT ""TEST.BAS""" & vbCrLf & _
        "    EDIT"
    
    ' --- LOAD ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "LOAD"
    HelpData(HelpCount).Summary = "LOAD    - Loads a program file."
    
    HelpData(HelpCount).Detail = _
        "LOAD ""filename"" loads a program. If no extension is given, .BAS is" & vbCrLf & _
        "assumed." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    LOAD ""GAME""      ' loads GAME.BAS" & vbCrLf & _
        "    LOAD ""UTIL.BAS"""
    
    ' --- LIST ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "LIST"
    HelpData(HelpCount).Summary = "LIST    - Lists program text or file contents."
    
    HelpData(HelpCount).Detail = _
        "LIST displays the currently loaded program." & vbCrLf & _
        "LIST ""filename"" displays the contents of any file." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    LIST" & vbCrLf & _
        "    LIST ""README.TXT"""
    
    ' --- FILES ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "FILES"
    HelpData(HelpCount).Summary = "FILES   - Lists files in the current directory."
    
    HelpData(HelpCount).Detail = _
        "FILES lists all files and folders in the current directory." & vbCrLf & _
        "FILES pattern$ lists only matching files." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    FILES" & vbCrLf & _
        "    FILES ""*.BAS""" & vbCrLf & _
        "    FILES ""*.*"""
    
    ' --- FREEFILE ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "FREEFILE"
    HelpData(HelpCount).Summary = "FREEFILE - Returns the next available file number."
    
    HelpData(HelpCount).Detail = _
        "FREEFILE returns an unused file number for OPEN. Each OPEN requires a" & vbCrLf & _
        "unique file number. FREEFILE ensures no conflicts." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    F = FREEFILE()" & vbCrLf & _
        "    OPEN ""DATA.TXT"" FOR OUTPUT AS #F"
    
    ' --- OPEN ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "OPEN"
    HelpData(HelpCount).Summary = "OPEN    - Opens a file for INPUT or OUTPUT."
    
    HelpData(HelpCount).Detail = _
        "OPEN filename$ FOR mode AS #filenumber" & vbCrLf & vbCrLf & _
        "Modes:" & vbCrLf & _
        "    INPUT   - Read from file" & vbCrLf & _
        "    OUTPUT  - Write to file (creates or overwrites)" & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    F = FREEFILE()" & vbCrLf & _
        "    OPEN ""TEST.TXT"" FOR OUTPUT AS #F" & vbCrLf & _
        "    PRINT #F, ""Hello!""" & vbCrLf & _
        "    CLOSE #F"
    
    ' --- PRINT # ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "PRINT #"
    HelpData(HelpCount).Summary = "PRINT # - Writes a line to an open file."
    
    HelpData(HelpCount).Detail = _
        "PRINT #filenumber, data writes text to a file opened for OUTPUT." & vbCrLf & _
        "A newline is automatically added." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    PRINT #F, ""This is a test line"""
    
    ' --- LINE INPUT # ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "LINE INPUT"
    HelpData(HelpCount).Summary = "LINE INPUT # - Reads a full line from a file."
    
    HelpData(HelpCount).Detail = _
        "LINE INPUT #filenumber, variable$ reads one full line from the file" & vbCrLf & _
        "without the newline character." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    LINE INPUT #G, A$" & vbCrLf & _
        "    PRINT A$"
    
    ' --- EOF ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "EOF"
    HelpData(HelpCount).Summary = "EOF     - Returns TRUE when end-of-file is reached."
    
    HelpData(HelpCount).Detail = _
        "EOF(filenumber) returns TRUE (-1) if no more data can be read from the" & vbCrLf & _
        "file. Used in loops to detect end-of-file." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    IF EOF(G) THEN EXIT FOR"
    
    ' --- CLOSE ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "CLOSE"
    HelpData(HelpCount).Summary = "CLOSE   - Closes an open file."
    
    HelpData(HelpCount).Detail = _
        "CLOSE #filenumber closes the file. All files should be closed when" & vbCrLf & _
        "finished to avoid locking or data loss." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    CLOSE #F"
        
 ' --- ENVIRON() ---
HelpCount = HelpCount + 1
HelpData(HelpCount).Keyword = "ENVIRON()"
HelpData(HelpCount).Summary = "ENVIRON() - Returns the value of an environment variable."

HelpData(HelpCount).Detail = _
    "ENVIRON(name$) returns the value of the specified environment variable." & vbCrLf & _
    "If the variable does not exist, an empty string is returned." & vbCrLf & vbCrLf & _
    "Examples:" & vbCrLf & _
    "    A = ENVIRON(""PATH"")" & vbCrLf & _
    "    PRINT ENVIRON(""USERNAME"")"

' --- ENVIRON (statement) ---
HelpCount = HelpCount + 1
HelpData(HelpCount).Keyword = "ENVIRON"
HelpData(HelpCount).Summary = "ENVIRON - Set an environment variable."

HelpData(HelpCount).Detail = _
    "ENVIRON name$, value$ sets an environment variable. This uses the same" & vbCrLf & _
    "syntax as the SetEnvironmentVariable API. Setting a value to an empty" & vbCrLf & _
    "string clears the variable." & vbCrLf & vbCrLf & _
    "Examples:" & vbCrLf & _
    "    ENVIRON ""TESTVAR"", ""Hello""" & vbCrLf & _
    "    ENVIRON ""MODE"", ""DEBUG""" & vbCrLf & _
    "    ENVIRON ""TEMP"", """"        ' Clear variable"
       
        
    ' --- TYPE ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "TYPE"
    HelpData(HelpCount).Summary = "TYPE    - Defines a user-defined structure (UDT)."
    
    HelpData(HelpCount).Detail = _
        "TYPE Name" & vbCrLf & _
        "    field definitions..." & vbCrLf & _
        "END TYPE" & vbCrLf & vbCrLf & _
        "UDTs allow grouping related data into a single variable." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    TYPE FILEINFO" & vbCrLf & _
        "        NAME AS STRING" & vbCrLf & _
        "        SIZE AS INTEGER" & vbCrLf & _
        "    END TYPE" & vbCrLf & vbCrLf & _
        "    DIM F AS FILEINFO"
    
    ' --- SYSVARS ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "SYSVARS"
    HelpData(HelpCount).Summary = "SYSVARS - Returns system information values."
    
    HelpData(HelpCount).Detail = _
        "SYSVARS(name$) returns system-level information. Available names:" & vbCrLf & _
        "    ""CurDir""  - Current directory" & vbCrLf & _
        "    ""AppPath"" - Path of the interpreter" & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    A = SysVars(""CurDir"")" & vbCrLf & _
        "    B = SysVars(""AppPath"")"
    
    ' --- CONST ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "CONST"
    HelpData(HelpCount).Summary = "CONST   - Defines a constant value."
    
    HelpData(HelpCount).Detail = _
        "CONST name = value creates a constant. Constants cannot be changed." & vbCrLf & vbCrLf & _
        "Example:" & vbCrLf & _
        "    CONST True = -1" & vbCrLf & _
        "    CONST False = 0"
    
    ' --- CLEAR ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "CLEAR"
    HelpData(HelpCount).Summary = "CLEAR   - Reset variables and set program line capacity."
    
    HelpData(HelpCount).Detail = _
        "CLEAR resets all variables, arrays, and program state. It also sets the" & vbCrLf & _
        "amount of available program line space. The optional numeric argument" & vbCrLf & _
        "specifies how many program lines are allocated." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    CLEAR            ' Reset and use default line capacity" & vbCrLf & _
        "    CLEAR 10000      ' Reset and allocate 10,000 program lines"

    
    ' --- PRINT ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "PRINT"
    HelpData(HelpCount).Summary = "PRINT   - Displays text or values on the screen."
    
    HelpData(HelpCount).Detail = _
        "PRINT outputs text, numbers, or expressions. A semicolon at the end" & vbCrLf & _
        "suppresses the newline. Commas create tab spacing." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    PRINT ""Hello""" & vbCrLf & _
        "    PRINT ""Value:""; A" & vbCrLf & _
        "    PRINT X, Y, Z" & vbCrLf & _
        "    PRINT ""Path: ""; SysVars(""CurDir"")"
    
    ' --- CHDIR ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "CHDIR"
    HelpData(HelpCount).Summary = "CHDIR   - Changes the current working directory."
    
    HelpData(HelpCount).Detail = _
        "CHDIR path$ changes the current directory. Relative and absolute paths" & vbCrLf & _
        "are supported. If the directory does not exist, an error occurs." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    CHDIR ""EXAMPLES""" & vbCrLf & _
        "    CHDIR ""C:\\DATA""" & vbCrLf & _
        "    CHDIR ""..""        ' go up one level"
    
    ' --- MKDIR ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "MKDIR"
    HelpData(HelpCount).Summary = "MKDIR   - Creates a new directory."
    
    HelpData(HelpCount).Detail = _
        "MKDIR path$ creates a new folder. If the folder already exists, an" & vbCrLf & _
        "error occurs." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    MKDIR ""SAVEGAMES""" & vbCrLf & _
        "    MKDIR ""C:\\PROJECTS\\TEST"""
    
    ' --- RMDIR ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "RMDIR"
    HelpData(HelpCount).Summary = "RMDIR   - Removes an empty directory."
    
    HelpData(HelpCount).Detail = _
        "RMDIR path$ deletes a directory. The directory must be empty or an" & vbCrLf & _
        "error will occur." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    RMDIR ""OLDLEVELS""" & vbCrLf & _
        "    RMDIR ""C:\\TEMP\\LOGS"""
    
    ' --- KILL ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "KILL"
    HelpData(HelpCount).Summary = "KILL    - Deletes a file."
    
    HelpData(HelpCount).Detail = _
        "KILL filename$ deletes the specified file. Wildcards are supported." & vbCrLf & _
        "If the file does not exist, an error occurs." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    KILL ""OLD.DAT""" & vbCrLf & _
        "    KILL ""*.TMP"""
    
    ' --- NAME ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "NAME"
    HelpData(HelpCount).Summary = "NAME    - Renames a file."
    
    HelpData(HelpCount).Detail = _
        "NAME oldname$ AS newname$ renames a file. Both names must include" & vbCrLf & _
        "paths if not in the current directory." & vbCrLf & vbCrLf & _
        "Examples:" & vbCrLf & _
        "    NAME ""DATA.TXT"" AS ""DATA.BAK""" & vbCrLf & _
        "    NAME ""C:\\OLD\\FILE1"" AS ""C:\\NEW\\FILE2"""
    

    ' --- VAL ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "VAL"
    HelpData(HelpCount).Summary = "VAL     - Converts string to numeric value."
    HelpData(HelpCount).Detail = _
        "VAL(text$) returns the numeric value at the start of text$." & vbCrLf & _
        "Example: N = VAL(""123"")"
    
    ' --- INSTR ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "INSTR"
    HelpData(HelpCount).Summary = "INSTR   - Returns position of substring."
    HelpData(HelpCount).Detail = _
        "INSTR(source$, find$) returns the 1-based position of find$ in source$." & vbCrLf & _
        "Returns 0 if not found." & vbCrLf & _
        "Example: P = INSTR(MYSTRING, ""abc"")"
    
    ' --- FILEEXISTS ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "FILEEXISTS"
    HelpData(HelpCount).Summary = "FILEEXISTS - Returns True if file exists."
    HelpData(HelpCount).Detail = _
        "FILEEXISTS(path$) returns True if the file at path$ exists, otherwise False." & vbCrLf & _
        "Example: IF FILEEXISTS(""data.txt"") THEN PRINT ""Found"""
    
    ' --- DIREXISTS ---
    HelpCount = HelpCount + 1
    HelpData(HelpCount).Keyword = "DIREXISTS"
    HelpData(HelpCount).Summary = "DIREXISTS - Returns True if directory exists."
    HelpData(HelpCount).Detail = _
        "DIREXISTS(path$) returns True if the directory at path$ exists, otherwise False." & vbCrLf & _
        "Example: IF DIREXISTS(""C:\TEMP"") THEN PRINT ""OK"""
    
    

    ' Add more entries here...

End Sub

Sub HELPSTMT()
    Dim P As String
    P = PeekToken()
    
    Dim KW As String

    KW = Trim$(UCase$(TOK))

    If KW = "" Then
        ShowGeneralHelp
    Else
        If P <> "" Then
            GETSYM
            ShowDetailedHelp KW + " " + Trim$(UCase$(TOK))
        Else
            ShowDetailedHelp KW
        End If
        
    End If
    SkipToEOL
End Sub

Sub ShowGeneralHelp()

    CLS
    COLOR 3, 0
    PRINTNL App.EXEName & " " & App.Major & "." & App.Minor & _
            "." & App.Revision & " - Built-in HELP"
    COLOR 7, 0
    PRINTNL ""

    PRINTNL "Commands:"
    PRINTNL "  HELP [keyword]     - Show help or detailed help"
    PRINTNL "  RUN                - Run program"
    PRINTNL "  LIST               - List program"
    PRINTNL "  SAVE/LOAD          - Save or load program"
    PRINTNL "  NEW                - Clear program and variables"
    PRINTNL "  SYSTEM/EXIT        - Exit interpreter"
    PRINTNL ""
    PRINTNL "  Command line options: /r (run) /d=true (debug)"
    PRINTNL "  ie: onyx_home.bas /r /d=true"
    PRINTNL ""
    PRINTNL " To Create a program either use the built in editor, or place a line number..."
    PRINTNL "ie: "
    PRINTNL "   10 Dim A%"
    PRINTNL "   20 A%=30"
    PRINTNL "   30 Print A%*10"
    PRINTNL ""
    PRINTNL " Note: Statements can be separted by : to place multiple statements per line"
    PRINTNL "  ie: Dim A As Integer:A=Instr(" + Chr(34) + "abcdef" + Chr(34) + "," + Chr(34) + "def" + Chr(34) + "):Print A"
    
    PAUSE
    PRINTNL "Statements:"
    

    Dim I As Integer
    Dim LineCount As Integer
    
    LineCount = 0
    
    For I = 1 To HelpCount
        PRINTNL "  " & HelpData(I).Summary
        LineCount = LineCount + 1
    
        If LineCount >= 22 Then
            PRINTNL ""
            PAUSE
            LineCount = 0
        End If
    Next I
    
    PRINTNL ""
    Locate 25, 30
    PRINTNL "Type HELP <keyword> for details."

End Sub

Sub ShowDetailedHelp(K As String)

    Dim I As Integer

    For I = 1 To HelpCount
        If HelpData(I).Keyword = K Then
            CLS
            COLOR 3, 0
            PRINTNL "HELP: " & K
            COLOR 7, 0
            PRINTNL ""
            PRINTNL HelpData(I).Detail
            PRINTNL ""
            Exit Sub
        End If
    Next I

    PRINTNL "No help available for '" & K & "'"

End Sub

