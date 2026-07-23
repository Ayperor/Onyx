Attribute VB_Name = "Consola"
Option Explicit
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)
Public Declare Function SetEnvironmentVariable Lib "kernel32" _
    Alias "SetEnvironmentVariableA" ( _
    ByVal lpName As String, _
    ByVal lpValue As String) As Long
'------------------------------------------------------------------------------
'5/25/2026
'
'This version of modSupport was adjusted to the new rtconsole and made with added functions
'that plain consola doesn't have. So far Onyx and littleDog are the only guests to the console.
'
'
'1/11/2025
'This is Supporting functions + it acts as a bridge by making the decision to
'use the Module Con, or the Class inside the debugging console.  Thus
'removing the need for messy conditionals in the actual program allowing for
'either to be used by changing false to true.
'
'This is kindof an experimental version of the Consola Module, and Con.
'MConsole.bas has A LOT but so far I'm leveraging very little.  I currently
'have I think 3 versions of modSupport.bas, and Con combinations.  Not on purpose
'there were more initially.
'
'The point was to end up with 1 debug console and that has been accomplished.
'
'In this one, BPRINT will print a vbCr UNLESS it finds "," or ";" at the end of
'what it's printing.
'
'I believe ULI2 has the most complete version for now although this one has more api
'built in.
'
Private Declare Function FreeConsole Lib "kernel32" () As Long

Global DebugMode As Boolean
'CDM Ent. Debug Console .NET version
Public DebugConsole As laConsola_NET.clsConsole 'Console_Window
'Public DebugConsole As Console_Window
Global Const CLSCHAR = " "
Global ConsoleOpened As Integer                 ' true if console has been successfully opened

Sub Initialize_Debug_Console(Optional DEBUG_OVERRIDE As Boolean = True)

    DebugMode = DEBUG_OVERRIDE

    
    If DebugMode Then
        Set DebugConsole = New laConsola_NET.clsConsole 'Console_Window           'Create Console.
        'Set DebugConsole = New Console_Window           'Create Console.
        
        DebugConsole.CLS                                'Clear Console.
        DebugConsole.Title = DebugConsole.INFO_TITLE & " v" & DebugConsole.INFO_VERSION
    Else
    If Con.Initialize() = conLaunchConsole Then
        ConsoleOpened = True
    Else
        ConsoleOpened = True
    End If
    
        Locate 0, 0, 0
        'SetCursorVisible False
        COLOR 7, 0
        'SetForegroundColour 7
        'SetBackgroundColour 0
        'Added
        Con.Title = App.EXEName & " v" & App.Major & "." & App.Minor & "." & App.Revision 'Set the title on the console window
    End If
    
    
End Sub

Public Sub ConsoleClosing()
    MsgBox "Console DLL is closing"
End Sub

'5/28/2026
Sub QUIT(Optional ErrorCode As Integer)

    If Not DebugMode Then
        Break = True
        FreeConsole
        UnloadAllForms
        'ExitProcess ErrorCode
    Else
        Call DebugConsole.DisposeConsole
        Set DebugConsole = Nothing
        UnloadAllForms
        'ExitProcess ErrorCode
    End If
  
    If App.LogMode = 0 Then     ' Running inside VB6 IDE
        End
    Else
        ExitProcess ErrorCode
    End If

End Sub

Private Sub UnloadAllForms()
    Dim f As Form
    For Each f In Forms
        Unload f
    Next
End Sub

'Sub QUIT(Optional ErrorCode As Integer)
'    ' If the console has been opened, then we have to free it or
'    ' there will be a "zombie" console hanging around.
'
'    If Not DebugMode Then
'        Break = True
'        FreeConsole
'        End
'    Else
'        Set DebugConsole = Nothing
'        End
'        End If
'
'End Sub

Sub SetTitle(Optional sTitle As String)
    If DebugMode Then
        If DebugConsole.FORMCLOSING = True Then
            QUIT
        End If
        
        If sTitle <> "" Then
            DebugConsole.Title = sTitle
        Else
            DebugConsole.Title = App.EXEName + " Version " & App.Major & "." & App.Minor & "." & App.Revision
        End If
    Else
        If sTitle <> "" Then
            Con.Title = sTitle
        Else
            Con.Title = App.EXEName + " Version " & App.Major & "." & App.Minor & "." & App.Revision
        End If
    End If
End Sub

Public Sub COLOR(Optional iFG As Integer, Optional iBG As Integer, Optional iBorder As Integer)   'COLOR [foreground%] [,[background%] [,border%]]
    'COLOR [foreground%] [,[background%] [,border%]]     Screen mode 0 (text only)
    'Not using iBorder
    '
    If DebugMode = True Then
        'This is a dummy function. DEBUGMODE does not support this function.
        DebugConsole.COLOR iFG, iBG
    Else
        If Not IsMissing(iFG) Then
            Con.ForeColor = iFG
        End If
        If Not IsMissing(iFG) Then
            Con.BackColor = iBG
        End If
    End If
End Sub

'DoINPUT$ is not implemented in Onyx
'Function TuINPUT$(PromptString As String, DoIQS As Integer, DoINL As Integer, numcommas As Long, repeatprompt As Integer) 'As String
''A front end routine to DoINPUT.  A routine that sits internal to modULI and will have to be removed but
''for now, this patches the issue.
'    If DebugMode Then
'        BPRINT PromptString
'        TuINPUT$ = DebugConsole.ReadLine()
'    Else
'        TuINPUT$ = DoINPUT$(PromptString, DoIQS, DoINL, numcommas, repeatprompt)
'    End If
'
'End Function

Public Function INKEY$()
    'Almost the same as LINE_INPUT but there is no string to print.
    If DebugMode Then
        'INKEY$ = DebugConsole.ReadLine()
                INKEY$ = DebugConsole.gInput()
    Else
        INKEY$ = Con.ReadLine()
    End If
End Function

Public Sub LINE_INPUT(sText As String, ByRef sReturn As String)
    
    If DebugMode Then
        If DebugConsole.FORMCLOSING = True Then
            QUIT
        End If
        
        If Right(sText, 1) = ";" Or Right(sText, 1) = "," Then
            sText = Left(sText, Len(sText) - 1)
            DebugConsole.Term_Write sText
        Else
            DebugConsole.Term_WriteLine sText
        End If
        
        '5/27/2026 - gInput is a test, fingers crossed.
        sReturn = DebugConsole.gInput()
        'Our normal input routine is the next line.
        'sReturn = DebugConsole.ReadLine()
    Else
        If Right(sText, 1) = ";" Or Right(sText, 1) = "," Then
            sText = Left(sText, Len(sText) - 1)
        End If
        sReturn = Con.ReadLine(sText)
    End If
End Sub

Public Sub BPRINT(sLine As String)
'Stands for BASIC PRINT
'Note:
'BPRINT requires a ; or a , on the end of the string if you're not looking
'for a newline.

    If DebugMode Then
        If DebugConsole.FORMCLOSING = True Then
            QUIT
        End If
        If Right(Trim(sLine), 1) = ";" Or Right(Trim(sLine), 1) = "," Then
            DebugConsole.Term_Write (Left(sLine, Len(sLine) - 1))
        Else
            DebugConsole.Term_Write (sLine & vbCrLf)
        End If
        
    Else
        If Right(Trim(sLine), 1) = ";" Or Right(Trim(sLine), 1) = "," Then
            Con.WriteLine (Left(sLine, Len(sLine) - 1)), False
        Else
            Con.WriteLine (sLine), True
        End If
        
    End If
End Sub

Public Sub PRINTL(sLine As String)
'Stands for PRINT LINE

    If DebugMode Then
        If DebugConsole.FORMCLOSING = True Then
            QUIT
        End If
    
        DebugConsole.Term_Write (sLine)
    Else
        Con.WriteLine (sLine) ', False
    End If
End Sub

Public Sub PRINTNL(sLine As String)
'Stands for PRINT + NEW LINE

    If DebugMode Then
        If DebugConsole.FORMCLOSING = True Then
            QUIT
        End If
    
        DebugConsole.Term_Write (sLine & vbLf)
    Else
        Con.WriteLine (sLine & vbCr)
    End If
End Sub

'------------------------------------------------
' Debugging Function
Public Sub Dbg(s1 As String, Optional s2 As String, Optional s3 As String)
    
    'The debug console only works in the Debugging console.
    If DebugMode Then
        If DebugConsole.FORMCLOSING = True Then
            QUIT
        End If
        
        Dim P As Boolean
        
        If s1 <> "" Then
            DebugConsole.Debug_Print (s1)
            P = True
        End If
        If s2 <> "" Then
            DebugConsole.Debug_Print (" : " + Chr(34) + s2 + Chr(34))
            P = True
        End If
        If s3 <> "" Then
            DebugConsole.Debug_Print (" : " + Chr(34) + s3 + Chr(34))
            P = True
        End If
        If P = True Then
            DebugConsole.Debug_Printline ""
        End If
    End If
End Sub

'------------------------------------------------
' User Debugging Function
Public Sub UDbg(s1 As String)
    'The debug console only works in the Debugging console.
    If DebugMode Then
        If DebugConsole.FORMCLOSING = True Then
            QUIT
        End If
        
        Dim P As Boolean
        
        If s1 <> "" Then
            If Right(s1, 1) = ";" Then
                DebugConsole.USER_Debug_Print (s1)
            Else
                DebugConsole.USER_Debug_Printline (s1)
            End If
            P = True
        End If
    End If
End Sub

Public Function Locate(Optional xRow As Integer, Optional yCol As Integer, Optional CurVisible As Integer)
    '5/7/2026 - (Currently no checking for optionals)
    Dim x As Integer, y As Integer
    
    If DebugMode Then
        If DebugConsole.FORMCLOSING = True Then
            QUIT
        End If
        DebugConsole.Locate xRow, yCol
'        If IsMissing(y) Or y = -1 Then
'            y = DebugConsole.CSRCOL
'        End If
'        DebugConsole.Locate x, y
    Else
        Con.CurrentY = y            'Correct syntax
        Con.CurrentX = x
        If Not IsMissing(CurVisible) Then
            Con.CursorVisible = True
        End If
    End If
End Function

Public Sub CLS()
    
    If DebugMode Then
        If DebugConsole.FORMCLOSING = True Then
            QUIT
        End If
        
        DebugConsole.CLS
        DebugConsole.Locate 0, 0
    Else
        ClearConsole
    End If
End Sub

'------------------------------------------------
' CodePrint Function
Public Sub CodePrint(s1 As String, s2 As String, s3 As String)
    'The debug console only works in the fake console.
    If DebugMode Then
        If DebugConsole.FORMCLOSING = True Then
            QUIT
        End If
        
        Dim P As Boolean
        
        If s2 <> "" Then
            DebugConsole.Code_Print (s1)
            P = True
        End If
        If s2 <> "" Then
            DebugConsole.Code_Print (" : " + Chr(34) + s2 + Chr(34))
            P = True
        End If
        If s3 <> "" Then
            DebugConsole.Code_Print (" : " + Chr(34) + s3 + Chr(34))
            P = True
        End If
        If P = True Then
            DebugConsole.Code_PrintLine ""
        End If
    Else
        'This may go back to the form... Idk
    
    End If
End Sub

'F+F+++++++++++++++++++++++++++++++++++++++++++++++++++
'Function: WriteLine
'
'Summary: Prints the output of a string
'
'Args: String WriteLine
'The string to be printed to the console's ouput buffer.
'
'Returns: None
'
'-----------------------------------------------------

Public Sub WriteLine(szOut As String)

    szOut = szOut + vbCrLf
    BPRINT szOut

End Sub

Public Sub Rite(szOut As String)
    BPRINT szOut
End Sub

Sub PAUSE(Optional say As String = "Press Enter to Continue")
Dim CursorX As Integer
Dim CursorY As Integer
Dim L As Integer

    If DebugMode Then
        If DebugConsole.FORMCLOSING = True Then
            QUIT
        End If
        
        Dim C As String
        L = Len(say)
        If L > 80 Then
            Locate 24, 0
        Else
            Locate 24, 40 - (L / 2)
        End If
        
        LINE_INPUT say, C
        'LINE_INPUT say, C
    Else
        CursorX = 0
        CursorY = 24
        Locate CursorX, CursorY
        ' Note: "Press any key" must fill up whole line...
        
        'OutputString strTemp + Space$(80 - Len(strTemp))
        'BPRINT (say + Space$(80 - Len(say)))
        ' Wait for "any" key
        'InputChar True, False  'Improper format
        Dim retChar As String, shit As String
        LINE_INPUT say + Space$(80 - Len(say)), retChar

        ConsoleOpened = False
    End If
    ' Set focus to main window (creation of console pulls
    ' focus away).
    'frmMain .Hide
    'frmMain.Show
End Sub

'*****************************************************************************
'FileExits - tests to see if a file exists (Chris)
'*****************************************************************************
'Public Function FileExists(filename As String) As Boolean
'    On Error GoTo ErrorTrap
'    FileExists = Not (Dir(filename) = "")
'    Exit Function
'
'ErrorTrap:
'    Resume Next
'
'End Function

Sub Complain(strOutput As String)
' Critical error
    Dim s1 As String, s2 As String, s3 As String
    
    's1 = "CriticalError:"
    's2 = LTrim$(Str$(lngCurrentToken)) + " [" + Token2Name(lngTokenArray(lngCurrentToken)) + "]: " + strOutput
    's3 = Token2Name(lngTokenArray(lngCurrentToken - 1)) + Token2Name(lngTokenArray(lngCurrentToken)) + Token2Name(lngTokenArray(lngCurrentToken + 1)) + Token2Name(lngTokenArray(lngCurrentToken + 2))
    
    
    Call Dbg(strOutput, s2, s3)
    PAUSE ("Press Enter to Close this window.")
    QUIT
End Sub

Public Sub ClearConsole()

' Clear the console and return the cursor to its home position
' at the top left corner.

    Dim spaces As String                              ' 80 x 25

    BPRINT spaces
    Locate 0, 0

End Sub

'helper functions added as wrappers for laConsola's built in helper functions
'the DOS command CD, but this one does and automatic CD /D
Public Sub CD(ByVal Path As String)
    DebugConsole.CD Path
'    If InStr(1, Path, ":") > 0 Then
'        ChDrive left$(Path, 1)
'    End If
'    If DirExists(Path) Then
'        ChDir Path
'    Else
'        BPRINT "Directory Not Found"
'    End If
End Sub

'This is also a part of the debug console, or you can use this one locally
Public Sub CAT(filename As String)
    If FileExists(filename) Then
        DebugConsole.CAT filename
    End If
End Sub

'This is also a part of the debug console, or you can use this one locally
Public Sub ListDirectory(ByVal Spec As String)
    If DebugConsole.FORMCLOSING = True Then
        QUIT
    End If
    DebugConsole.ListDirectory Spec
End Sub

''a watered down version of the DIR, or ls command
'Public Sub ListDirectory(ByVal Spec As String)
'
'    Dim FN As String
'    Dim BasePath As String
'    Dim P As Long
'
'    Spec = Trim$(Spec)
'
'    If Spec = "" Then
'        Spec = CurDir$ & "\*.*"
'    End If
'
'    If right$(Spec, 1) = "\" Then
'        Spec = Spec & "*.*"
'    End If
'
'    '========================================
'    ' GET DIRECTORY PORTION
'    '========================================
'
'    P = InStrRev(Spec, "\")
'
'    If P > 0 Then
'        BasePath = left$(Spec, P)
'    Else
'        BasePath = CurDir$ & "\"
'    End If
'
'    '========================================
'    ' DIRECTORIES FIRST
'    '========================================
'
'    FN = Dir$(BasePath & "*", vbDirectory)
'    Dim t As Date
'    Do While FN <> ""
'
'        If FN <> "." And FN <> ".." Then
'
'            If (GetAttr(BasePath & FN) And vbDirectory) <> 0 Then
'                t = FileDateTime(BasePath & FN)
'                'BPRINT "<DIR> " & FN
'                BPRINT Format$(FileDateTime(BasePath & FN), "yyyy-mm-dd hh:nn") & "  [" & FN & "]"
'            End If
'
'        End If
'
'        FN = Dir$
'
'    Loop
'
'    '========================================
'    ' FILES MATCHING SPEC
'    '========================================
'
'    FN = Dir$(Spec)
'
'    Do While FN <> ""
'
'        If (GetAttr(BasePath & FN) And vbDirectory) = 0 Then
'            'BPRINT "      " & FN
'            t = FileDateTime(BasePath & FN)
'            BPRINT Format$(FileDateTime(BasePath & FN), "yyyy-mm-dd hh:nn") & "  " & FN
'        End If
'
'        FN = Dir$
'
'    Loop
'
'End Sub

'the fancy version of QB's files... this one returns a collection.
'Public Function GetFiles(ByVal Spec As String) As Collection
'
'    Dim Items As New Collection
'
'    Dim FN As String
'    Dim BasePath As String
'    Dim P As Long
'
'    Spec = Trim$(Spec)
'
'    If Spec = "" Then
'        Spec = CurDir$ & "\*.*"
'    End If
'
'    If right$(Spec, 1) = "\" Then
'        Spec = Spec & "*.*"
'    End If
'
'    '========================================
'    ' GET DIRECTORY PORTION
'    '========================================
'
'    P = InStrRev(Spec, "\")
'
'    If P > 0 Then
'        BasePath = left$(Spec, P)
'    Else
'        BasePath = CurDir$ & "\"
'    End If
'
'    '========================================
'    ' DIRECTORIES FIRST
'    '========================================
'
'    FN = Dir$(BasePath & "*", vbDirectory)
'
'    Do While FN <> ""
'
'        If FN <> "." And FN <> ".." Then
'
'            If (GetAttr(BasePath & FN) And vbDirectory) <> 0 Then
'                Items.Add "[" & FN & "]"
'            End If
'
'        End If
'
'        FN = Dir$
'
'    Loop
'
'    '========================================
'    ' FILES MATCHING SPEC
'    '========================================
'
'    FN = Dir$(Spec)
'
'    Do While FN <> ""
'
'        If (GetAttr(BasePath & FN) And vbDirectory) = 0 Then
'            Items.Add FN
'        End If
'
'        FN = Dir$
'
'    Loop
'
'    Set GetFiles = Items
'
'End Function

'GetFiles: A version of the QB files command that returns the list instead of displaying it.
'this version returns a string array for use in almost any language, even a toy.
Public Function GetFiles(ByVal Spec As String) As String()

    If DebugConsole.FORMCLOSING = True Then
        QUIT
    End If

    Dim Temp() As String
    Dim Count As Long

    Dim FN As String
    Dim BasePath As String
    Dim P As Long

    Spec = Trim$(Spec)

    If Spec = "" Then
        Spec = CurDir$ & "\*.*"
    End If

    If Right$(Spec, 1) = "\" Then
        Spec = Spec & "*.*"
    End If

    '========================================
    ' GET DIRECTORY PORTION
    '========================================

    P = InStrRev(Spec, "\")

    If P > 0 Then
        BasePath = Left$(Spec, P)
    Else
        BasePath = CurDir$ & "\"
    End If

    ' start empty array
    ReDim Temp(0 To 0)
    Count = -1

    '========================================
    ' DIRECTORIES FIRST
    '========================================

    FN = Dir$(BasePath & "*", vbDirectory)

    Do While FN <> ""

        If FN <> "." And FN <> ".." Then

            If (GetAttr(BasePath & FN) And vbDirectory) <> 0 Then

                Count = Count + 1
                ReDim Preserve Temp(0 To Count)
                Temp(Count) = "[" & FN & "]"

            End If

        End If

        FN = Dir$

    Loop

    '========================================
    ' FILES MATCHING SPEC
    '========================================

    FN = Dir$(Spec)

    Do While FN <> ""

        If (GetAttr(BasePath & FN) And vbDirectory) = 0 Then

            Count = Count + 1
            ReDim Preserve Temp(0 To Count)
            Temp(Count) = FN

        End If

        FN = Dir$

    Loop

    GetFiles = Temp

End Function


'Helper Function to see that a folder exists
Public Function DirExists(ByVal Path As String) As Boolean
    On Error Resume Next
    
    DirExists = ((GetAttr(Path) And vbDirectory) = vbDirectory)
    
    On Error GoTo 0
End Function

'helper function to see if a file exists
Public Function FileExists(ByVal FilePath As String) As Boolean
    Dim Attr As Long
    
    On Error Resume Next
    Attr = GetAttr(FilePath)
    FileExists = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function


