Attribute VB_Name = "mLexer"
Option Explicit

'not in use
Private Declare Sub Sleep Lib "kernel32" (Optional ByVal dwMilliseconds As Long = 1)

Global DQ As String
Global THELIN As String, ch As String, TOK As String

'Program Container
Global MAX_LINES As Long
Global PGM() As String

'global VARS(26) As Integer
Global CURLINE As Integer, NUM As Integer
Global TEXTP As Integer, ERRORS As Integer

Public Enum TokenTypes
    TOK_NONE = 0
    TOK_IDENT = 1
    TOK_NUMBER = 2
    TOK_STRING = 3
    TOK_SYMBOL = 4
End Enum

Global TOKTYPE As Integer

Private ErrorSTRING As String

'5/21/2026 - New Routine

Public Function TokTypeToName(TT As Integer) As String
    Select Case TT
        Case TOK_NONE '0
            TokTypeToName = "TOK_NONE"
        Case TOK_IDENT ' 1
            TokTypeToName = "TOK_IDENT"
        Case TOK_NUMBER ' 2
            TokTypeToName = "TOK_NUMBER"
        Case TOK_STRING ' 3
            TokTypeToName = "TOK_STRING"
        Case TOK_SYMBOL ' 4
            TokTypeToName = "TOK_SYMBOL"
        Case Else
            TokTypeToName = "WTF"
    End Select
    
End Function

'5/19/2026 - New routine
'PeekToken - Looks at the next token without advancing.
'
Function PeekToken() As String
    'LastFunction = ThisFunction
    'ThisFunction = "PeekToken"
    
    Dim saveTextPos As Integer
    Dim saveTok As String
    Dim saveTokType As Integer
    Dim saveCH As String

    saveTextPos = TEXTP
    saveTok = TOK
    saveTokType = TOKTYPE
    saveCH = ch

    Call GETSYM

    PeekToken = TOK

    TEXTP = saveTextPos
    TOK = saveTok
    TOKTYPE = saveTokType
    ch = saveCH

End Function

'orig
Function MATCH%(s As String)
    'LastFunction = ThisFunction
    'ThisFunction = "MATCH"
    MATCH% = 0
    If UCase(TOK) = s Then
        MATCH% = 1
        Call GETSYM
    End If
End Function

Sub EXPECT(s As String)

    If MATCH(s) <> 0 Then
        Exit Sub
    End If
    
    ERRORS = 1
    
    ErrorSTRING = "EXPECT(" + s + ")" + " BUT FOUND " + "'" + TOK + "'"
    Report ErrorSTRING, ThisFunction, LastFunction
End Sub

Sub GETCH()
    'LastFunction = ThisFunction
    'ThisFunction = "GETCH"
    
    If TEXTP > Len(THELIN) Then
        ch = ""
        Exit Sub
    End If
    ch = Mid$(THELIN, TEXTP, 1)
    TEXTP = TEXTP + 1
    
End Sub

Sub INITGETSYM(n As Integer)
    'LastFunction = ThisFunction
    'ThisFunction = "INITGETSYM"
    
    CURLINE = n
    TEXTP = 1
    THELIN = PGM(CURLINE)
'    If THELIN <> "" And n > 0 Then
'        Dbg CStr(n), CStr(THELIN), TOK
'    End If
    ch = " "
    Call GETSYM
End Sub

Sub GETSYM()
    TOK = ""
    '5/20/2026 - This is the original line...
    'While ch <= " "
    'I'm trying this, but I'm not sure it helps.
    While ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Or ch = ":"
        If ch = "" Then
            Exit Sub
        End If
        Call GETCH
    Wend


    TOK = ch
    'If InStr(",;=+-*/()#", ch) > 0 Then Call GETCH: Exit Sub
    'Added vb Comment Character... works with my EOL
    If InStr(",;=+-*/().#", ch) > 0 Then Call GETCH: Exit Sub
    If ch = "'" Then
        Call SkipToEOL
        Exit Sub
    End If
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
    If IsSymbol(ch) Then    'test code because I'd like to use A$, A%
        Call READIDENT
        Exit Sub
    End If
    If IsDigit(ch) Then
        Call READINT
        Exit Sub
    End If
    
    ErrorSTRING = "GETSYM(): ERROR-> Line: " + CStr(CURLINE) + "'" + ch + "'"
    Report ErrorSTRING, ThisFunction, LastFunction
    
    ERRORS = 1
End Sub

'5/8/2026 - New...  replaces If ch >= "A" And ch <= "Z" Then interactions everywhere.
Private Function IsIdentChar(ByVal ch As String, ByVal isFirst As Boolean) As Boolean

    If isFirst Then
        IsIdentChar = IsAlpha(ch)
        Exit Function
    End If

    IsIdentChar = IsAlphaNumeric(ch) Or IsSymbol(ch) 'Or (ch = "_")

End Function

'5/9/2026 - Replaced due to a problem with custom Identifiers
Sub READIDENT()
    TOKTYPE = TOK_IDENT

    Dim isFirst As Integer
    isFirst = 1

    TOK = ""

     While IsIdentChar(ch, isFirst)
        TOK = TOK + ch
        isFirst = False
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
            ErrorSTRING = "READSTR(): String NOT Terminated"
            ERRORS = 1
            Report ErrorSTRING, ThisFunction, LastFunction
            Exit Sub
        End If

        TOK = TOK & ch
        Call GETCH

    Wend

    Call GETCH

End Sub

'5/25/2026
Sub SkipToEOL()
    While ch <> "" And ch <> ":"
        Call GETCH
    Wend
    Call GETSYM
End Sub

'Generic Support functions for lex/parse
Public Function IsAlpha(ByVal ch As String) As Boolean
    IsAlpha = (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z")
End Function

Public Function IsDigit(ByVal ch As String) As Boolean
    IsDigit = (ch >= "0" And ch <= "9")
End Function

Public Function IsAlphaNumeric(ByVal ch As String) As Boolean
    IsAlphaNumeric = IsAlpha(ch) Or IsDigit(ch)
End Function

Public Function IsSymbol(ByVal ch As String) As Boolean
'Just a test to allow A$, A% as variables
    IsSymbol = (ch = "$") Or (ch = "%") Or (ch = "_")
End Function

Function IsWhiteSpace(ByVal s As String) As Boolean

    If s = " " Then
        IsWhiteSpace = True
    ElseIf s = vbTab Then
        IsWhiteSpace = True
    ElseIf s = vbCr Then
        IsWhiteSpace = True
    ElseIf s = vbLf Then
        IsWhiteSpace = True
    Else
        IsWhiteSpace = False
    End If

End Function

