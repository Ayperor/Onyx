Attribute VB_Name = "APIs"
'------------------------------------[API declarations]----------------------------------
Global Const STD_INPUT_HANDLE = -10
Global Const STD_OUTPUT_HANDLE = -11
Global Const STD_ERROR_HANDLE = -12
Global Const INVALID_HANDLE_VALUE = -1
Global Const FOREGROUND_BLUE = &H1                           ' text color contains blue.
Global Const FOREGROUND_GREEN = &H2                          ' text color contains green.
Global Const FOREGROUND_RED = &H4                            ' text color contains red.
Global Const FOREGROUND_INTENSITY = &H8                      ' text color is intensified.
Global Const BACKGROUND_BLUE = &H10                          ' background color contains blue.
Global Const BACKGROUND_GREEN = &H20                         ' background color contains green.
Global Const BACKGROUND_RED = &H40                           ' background color contains red.
Global Const BACKGROUND_INTENSITY = &H80                     ' background color is intensified.
Global Const KEY_EVENT = &H1                                 ' Event contains key event record
Global Const MOUSE_EVENT = &H2                               ' Event contains mouse event record
Global Const WINDOW_BUFFER_SIZE_EVENT = &H4                  ' Event contains window change event record
Global Const MENU_EVENT = &H8                                ' Event contains menu event record
Global Const FOCUS_EVENT = &H10                              ' event contains focus change
Global Const RIGHT_ALT_PRESSED = &H1                         ' the right alt key is pressed.
Global Const LEFT_ALT_PRESSED = &H2                          ' the left alt key is pressed.
Global Const RIGHT_CTRL_PRESSED = &H4                        ' the right ctrl key is pressed.
Global Const LEFT_CTRL_PRESSED = &H8                         ' the left ctrl key is pressed.
Global Const SHIFT_PRESSED = &H10                            ' the shift key is pressed.
Global Const NUMLOCK_ON = &H20                               ' the numlock light is on.
Global Const SCROLLLOCK_ON = &H40                            ' the scrolllock light is on.
Global Const CAPSLOCK_ON = &H80                              ' the capslock light is on.
Global Const ENHANCED_KEY = &H100                            ' the key is enhanced.

Public Type SMALL_RECT
    Left As Integer
    Top As Integer
    Right As Integer
    Bottom As Integer
End Type

Public Type COORD
    x As Integer
    y As Integer
End Type

Public Type CHAR_INFO
    'UnicodeChar As String * 2
    AsciiChar As String * 1
    Attributes As Integer
End Type

Public Type CONSOLE_CURSOR_INFO
    dwSize As Long
    bVisible As Long
End Type

Public Type KEY_EVENT_RECORD
    bKeyDown As Long
    wRepeatCount As Integer
    wVirtualKeyCode As Integer
    wVirtualScanCode As Integer
    AsciiChar As Integer 'As Byte
    'UnicodeChar As String * 2
    dwControlKeyState As Long
End Type

Public Type INPUT_RECORD
    EventType As Integer
    KeyEvent As KEY_EVENT_RECORD
End Type

Public region As SMALL_RECT
Public mycoord As COORD
Public mycharinfo As CHAR_INFO
Public CursorX As Integer
Public CursorY As Integer
Public foregroundcol As Integer
Public backgroundcol As Integer

' Handles/stuff for console API
Public hstdinput As Long
Public hstdoutput As Long
Public oldmode As Long
Public inbuffer As String
Public outbuffer As Integer 'As Byte
Public eventbuffer As INPUT_RECORD
Public junk As Long                                      ' we use this for numCharsWritten and numCharsRead
Public mycursorinfo As CONSOLE_CURSOR_INFO
Public CursorVisible As Integer
Public CursorSize As Long
' **********
'--------------------------[Globals and constants from the interpreter]------------------
' API's
Public Declare Function AllocConsole Lib "kernel32.dll" () As Boolean
Public Declare Function FreeConsole Lib "kernel32.dll" () As Boolean
Public Declare Function GetStdHandle Lib "kernel32.dll" (ByVal nStdHandle As Long) As Long
Public Declare Function GetConsoleMode Lib "kernel32.dll" (ByVal hConsoleHandle As Long, ByRef lpMode As Long) As Long
Public Declare Function SetConsoleMode Lib "kernel32.dll" (ByVal hConsoleHandle As Long, ByVal dwMode As Long) As Long
Public Declare Function WriteConsole Lib "kernel32.dll" Alias "WriteConsoleA" (ByVal hConsoleOutput As Long, ByVal lpBuffer As Long, ByVal nNumberOfCharsToWrite As Long, ByRef lpNumberOfCharsWritten As Long, ByVal lpReserved As Long) As Long
Public Declare Function WriteConsoleOutputCharacter Lib "kernel32.dll" Alias "WriteConsoleOutputCharacterA" (ByVal hConsoleOutput As Long, ByVal lpBuffer As Long, ByVal nNumberOfCharsToWrite As Long, ByVal dwWriteCoord As Long, ByRef lpNumberOfCharsWritten As Long) As Long
Public Declare Function ReadConsole Lib "kernel32.dll" Alias "ReadConsoleA" (ByVal hConsoleInput As Long, ByRef lpBuffer As Any, ByVal nNumberOfCharsToRead As Long, ByRef lpNumberOfCharsRead As Long, ByVal lpReserved As Long) As Long
Public Declare Function ReadConsoleInput Lib "kernel32.dll" Alias "ReadConsoleInputA" (ByVal hConsoleInput As Long, ByRef lpBuffer As Any, ByVal nLength As Long, ByRef lpNumberOfEventsRead As Long) As Long
Public Declare Function GetNumberOfConsoleInputEvents Lib "kernel32.dll" (ByVal hConsoleInput As Long, ByRef lpcNumberOfEvents As Long) As Long
Public Declare Function SetConsoleScreenBufferSize Lib "kernel32.dll" (ByVal hConsoleOutput As Long, ByVal dwSize As Long) As Boolean
Public Declare Function SetConsoleCursorPosition Lib "kernel32.dll" (ByVal hConsoleOutput As Long, ByVal dwCursorPosition As Long) As Long
Public Declare Function SetConsoleCursorInfo Lib "kernel32.dll" (ByVal hConsoleOutput As Long, ByRef lpConsoleCursorInfo As CONSOLE_CURSOR_INFO) As Long
Public Declare Function GetConsoleCursorInfo Lib "kernel32.dll" (ByVal hConsoleOutput As Long, ByRef lpConsoleCursorInfo As CONSOLE_CURSOR_INFO) As Long
Public Declare Function ScrollConsoleScreenBuffer Lib "kernel32.dll" Alias "ScrollConsoleScreenBufferA" (ByVal hConsoleOutput As Long, ByRef lpScrollRectangle As SMALL_RECT, ByVal lpClipRectangle As Long, ByVal dwDestinationOrigin As Long, ByRef lpFill As CHAR_INFO) As Long
Public Declare Function SetConsoleTextAttribute Lib "kernel32.dll" (ByVal hConsoleOutput As Long, ByVal hConsoleOutput As Long) As Long
Public Declare Function WriteConsoleOutputAttribute Lib "kernel32.dll" (ByVal hConsoleOutput As Long, ByRef lpAttribute As Long, ByVal nLength As Long, ByVal dwWriteCoord As Long, ByRef lpNumberOfAttrsWritten As Long) As Long
Public Declare Function FillConsoleOutputAttribute Lib "kernel32.dll" (ByVal hConsoleOutput As Long, ByVal wAttribute As Long, ByVal nLength As Long, ByVal dwWriteCoord As Long, ByRef lpNumberOfAttrsWritten As Long) As Long
Public Declare Function GetLastError Lib "kernel32.dll" () As Long
'Added
Public Declare Function SetConsoleTitle Lib "kernel32" Alias "SetConsoleTitleA" (ByVal lpConsoleTitle As String) As Long


'''''F U N C T I O N S''''''''''''''''''''''''''''''''''

'
'
'These routines are from ULI.  They have more to do with the console than the program so they have been
'moved here.  Hopefully I can replace them.
'

'
'
Public Sub Backspace()

' Does a backspace on the console (go back one cursor
' position, space, go back one cursor position).

    CursorX = CursorX - 1
    If CursorX < 0 Then
        CursorX = 79
        CursorY = CursorY - 1
    End If
    OutputString " "
    CursorX = CursorX - 1
    If CursorX < 0 Then
        CursorX = 79
        CursorY = CursorY - 1
    End If
    SetCursorPosition CursorX, CursorY

End Sub

Public Sub SetCursorPosition(locateX As Integer, locateY As Integer)

' Sets the console cursor to row locateY and column locateX
' Will ignore them if they are out of range

    If locateX >= 0 And locateX <= 79 Then
        If locateY >= 0 And locateY <= 24 Then
            CursorX = locateX
            CursorY = locateY
            If SetConsoleCursorPosition(hstdoutput, CursorY * &H10000 + CursorX) = 0 Then
                Complain "SetConsoleCursorPosition() failed"
            End If
            mycursorinfo.bVisible = CursorVisible
            mycursorinfo.dwSize = CursorSize
            If SetConsoleCursorInfo(hstdoutput, mycursorinfo) = 0 Then
                Complain "SetConsoleCursorInfo() failed"
            End If
        End If
    End If

End Sub

Public Sub SetCursorVisible(Visible As Integer)

' Set the visibility of the console cursor (If visible is True
' cursor will be visible. If visible is False cursor will be
' invisible.)

    If GetConsoleCursorInfo(hstdoutput, mycursorinfo) = 0 Then
        Complain "GetConsoleCursorInfo() failed"
    End If
    CursorVisible = Visible
    If Visible Then
        mycursorinfo.bVisible = 1
    Else
        mycursorinfo.bVisible = 0
    End If
    If SetConsoleCursorInfo(hstdoutput, mycursorinfo) = 0 Then
        Complain "SetConsoleCursorInfo() failed"
    End If

End Sub

Public Function GetCursorVisible%() 'As Boolean

' Returns whether the cursor is visible or not

    If GetConsoleCursorInfo(hstdoutput, mycursorinfo) = 0 Then
        Complain "GetConsoleCursorInfo() failed"
    End If
    CursorVisible = mycursorinfo.bVisible
    GetCursorVisible = CursorVisible

End Function

Public Sub SetCursorSize(insize As Long)

' Set the cursor size to insize

    If GetConsoleCursorInfo(hstdoutput, mycursorinfo) = 0 Then
        Complain "GetConsoleCursorInfo() failed"
    End If
    CursorSize = insize
    mycursorinfo.dwSize = CursorSize
    If SetConsoleCursorInfo(hstdoutput, mycursorinfo) = 0 Then
        Complain "SetConsoleCursorInfo() failed"
    End If

End Sub

Public Function GetCursorSize&() 'As Long

' Get the current cursor size
    If GetConsoleCursorInfo(hstdoutput, mycursorinfo) = 0 Then
        Complain "GetConsoleCursorInfo() failed"
    End If
    CursorSize = mycursorinfo.dwSize
    GetCursorSize = CursorSize

End Function

Public Sub ScrollConsole()

' Scroll the text console upwards (as in move a the block of
' text from (0,1)-(79,23) up one block).

    region.Top = 1
    region.Left = 0
    region.Right = 79
    region.Bottom = 23
    mycharinfo.AsciiChar = " "
    mycharinfo.Attributes = foregroundcol + backgroundcol * &H10
    If ScrollConsoleScreenBuffer(hstdoutput, region, &H0, &H0, mycharinfo) = 0 Then
        Complain "ScrollConsoleScreenBuffer() failed"
    End If

End Sub

Public Sub ClearConsole()

' Clear the console and return the cursor to its home position
' at the top left corner.

    Dim spaces As String                              ' 80 x 25

    spaces = Space$(2000)
    SetCursorPosition 0, 0
    If WriteConsole(hstdoutput, StrPtr(spaces), Len(spaces), junk, 0) = 0 Then
        Complain "WriteConsole failed"
    End If
    ' Make sure characters are the right colour
    If FillConsoleOutputAttribute(hstdoutput, foregroundcol + backgroundcol * &H10, Len(spaces), 0, junk) = 0 Then
        Complain "FillConsoleOutputAttribute failed"
    End If
    SetCursorPosition 0, 0
    CursorX = 0
    CursorY = 0

End Sub

Public Sub SetForegroundColour(incolour As Integer)

' Sets the foreground colour to incolour, which is a QuickBasic
' colour.
' Note: The character attributes for SetConsoleTextAttribute()
' just happen to correspond to their QB colours!

    foregroundcol = incolour And 15                   ' don't support blinking

End Sub

Public Sub SetBackgroundColour(incolour As Integer)

' Sets the background colour to incolour, which is a QuickBasic
' colour.
' Note: The character attributes for SetConsoleTextAttribute()
' just happen to correspond to their QB colours!

    backgroundcol = incolour And 15                   ' don't support blinking

End Sub

'
'Chris: Took a few functions out of here and moved them to APIs.bas
'

Function DoINPUT$(PromptString As String, DoIQS As Integer, DoINL As Integer, numcommas As Long, repeatprompt As Integer) 'As String

' INPUTs a string and returns it, just as INPUT would
' Prints PromptString, a question mark if DoIQS is true, and
' prints a newline after user input if DoINL is true. Will
' display "redo from start" if numcommas does not match the
' actual number of commas.
' Will re-print PromptString if repeatprompt is true

    Dim inputtedstring As String                      ' string received by InputString
    Dim ValidInput As Integer                         ' was the input valid?
    Dim actualnumcommas As Long                       ' actualy number of commas
    Dim i As Long
    Dim firsttime As Integer
    Dim oldcursorvisible As Integer

    ' Save old cursor visibility
    oldcursorvisible = GetCursorVisible
    ' Enable cursor
    SetCursorVisible True

    ' Validate input...
    ValidInput = True
    firsttime = True
    Do
        If Not ValidInput Then
            'OutputString Chr$(13)
            BPRINT Chr$(13)
            'OutputString "Redo from start"
            BPRINT "Redo from start"
            'OutputString Chr$(13)
            BPRINT Chr$(13)
        End If
        If PromptString <> "" And (firsttime Or repeatprompt) Then
            'OutputString PromptString
            BPRINT PromptString
        End If
        If DoIQS Then
            'OutputString "? "
            BPRINT "? "
        End If
        inputtedstring = InputString
        If DoINL Then
            'OutputString Chr$(13)
            BPRINT Chr$(13)
        End If
        ' First count number of commas
        actualnumcommas = 0
        For i = 1 To Len(inputtedstring)
            If Mid$(inputtedstring, i, 1) = "," Then actualnumcommas = actualnumcommas + 1
        Next i
        If actualnumcommas <> numcommas Then
            ValidInput = False
        Else
            ' TODO: Do more checking in here
            ValidInput = True
        End If
        firsttime = False
    Loop Until ValidInput
    DoINPUT = inputtedstring

    ' Restore old cursor visiblity
    SetCursorVisible oldcursorvisible

End Function

Function InputChar$(WaitKey As Integer, Extended As Integer) 'As String

' Inputs one character from console
' If WaitKey is True, InputChar() only returns when a key down
' is actually received, otherwise if there is no key it returns
' a blank string.
' If Extended is True then extended keyboard events will be
' returned.

    Dim CharReceived As Integer
    Dim numevents As Long
    Dim resultstring As String

    CharReceived = False
    Do
        If WaitKey = False Then
            ' Check if there are even any key events. If there are none
            ' just return a null string.
            If GetNumberOfConsoleInputEvents(hstdinput, numevents) = 0 Then
                Complain "GetNumberOfConsoleInputEvents() failed: " + Str$(GetLastError)
            Else
                If numevents = 0 Then
                    InputChar = ""
                    Exit Function
                End If
            End If
        End If
        If ReadConsoleInput(hstdinput, eventbuffer, 1, junk) = 0 Then
            Complain "ReadConsoleInput() failed: " + Str$(GetLastError)
        Else
            If eventbuffer.KeyEvent.bKeyDown = 1 And eventbuffer.EventType = KEY_EVENT Then
                If eventbuffer.KeyEvent.AsciiChar <> 0 Then
                    InputChar = Chr$(eventbuffer.KeyEvent.AsciiChar)
                    CharReceived = True
                ElseIf (eventbuffer.KeyEvent.dwControlKeyState And ENHANCED_KEY) = ENHANCED_KEY And Extended Then
                    Select Case eventbuffer.KeyEvent.wVirtualKeyCode
                        Case &H25                     ' VK_LEFT
                            resultstring = "K"
                        Case &H26                     ' VK_UP
                            resultstring = "H"
                        Case &H27                     ' VK_RIGHT
                            resultstring = "M"
                        Case &H28                     ' VK_DOWN
                            resultstring = "P"
                        Case Else
                            resultstring = Chr$(eventbuffer.KeyEvent.wVirtualKeyCode)
                    End Select
                    InputChar = Chr$(0) + resultstring
                    CharReceived = True
                End If
            End If
        End If
    Loop Until CharReceived

End Function

Function InputString$() 'As String

' Inputs a string as INPUT would (ie. terminated by
' enter)

    Dim tempstr As String
    Dim onechar As String * 1
    If CursorY = 23 Then
        DebugPrint "" + ";"
    End If
    tempstr = ""
    Do
        onechar = InputChar(True, False)
        If onechar <> Chr$(13) And onechar <> Chr$(10) Then
            If onechar = Chr$(8) Then
                If Len(tempstr) > 0 Then
                    ' backspace
                    ' WARNING: If tempstr is bigger than the whole
                    ' screen, it is possible for the user to backspace
                    ' into a negative Y region and cause an error!
                    tempstr = Right$(tempstr, Len(tempstr) - 1)
                    Backspace
                End If
            Else
                'OutputString onechar
                BPRINT onechar
                tempstr = tempstr + onechar
            End If
        End If
    Loop Until onechar = Chr$(13) Or onechar = Chr$(10)
    InputString = tempstr

End Function



