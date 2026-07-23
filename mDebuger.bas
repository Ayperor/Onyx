Attribute VB_Name = "mDebuger"
Option Explicit

Global DEBUGTRACE As Boolean

Global ThisFunction As String
Global LastFunction As String
Global ExpectedRETURN As String

Sub TraceSTMT()
    LastFunction = ThisFunction
    ThisFunction = "TraceSTMT"
    
    'Dbg "TraceSTMT()", TOK, "EXPECTING ON/OFF OR Nothing"
    
    If UCase$(TOK) = "ON" Then
        DEBUGTRACE = True
        
    ElseIf UCase$(TOK) = "OFF" Then
        DEBUGTRACE = False
        
    ElseIf TOK = "" Then   'Just getting trace status
        If DEBUGTRACE = True Then
            PRINTNL ("TRACE IS ON")
        Else
            PRINTNL ("TRACE IS OFF")
        End If
    Else
        PRINTNL ("WTF IS " + TOK)
    End If
    GETSYM
End Sub

'6/4/2026 - GPT is loosing it so I'm retaining the 6/3/2026 PRINTSTMT2
Sub DEBUGPRINTSTMT()

    LastFunction = ThisFunction
    ThisFunction = "DEBUGPRINTSTMT"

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

                DebugConsole.USER_Debug_Print STRINGEXPR() '& ";"

            Else

                DebugConsole.USER_Debug_Print CStr(EXPRESSION()) '& ";"

            End If

HandleSeparator:

            If MATCH(",") = 0 And MATCH(";") = 0 Then
                Exit Do
            End If

            intPRINTNL = 0

        Loop

        If intPRINTNL <> 0 Then
            DebugConsole.USER_Debug_PrintLine ""
        End If

    End If

End Sub

' Debugging Function
Public Sub Report(s1 As String, Optional s2 As String, Optional s3 As String)
    
    'The debug console only works in the Debugging console.
    If DebugMode Then
        If DebugConsole.FORMCLOSING = True Then
            QUIT
        End If
        
        Dim P As Boolean
        
        'Print Error to Main Screen
        PRINTNL ("Line " + CStr(CURLINE) + ":" + s1)
        ' Show the source line in the main window
        PRINTNL THELIN
        
        ' Show caret under the error position
        PRINTNL CaretLine(TEXTP)

        If DEBUGTRACE = True Then
            DebugConsole.Debug_Print ("Error:(" + CStr(ERRORS) + "):")
            DebugConsole.Debug_Printline ("Line: " + CStr(CURLINE))
            DebugConsole.Debug_Printline (vbTab + "LineTXT :" + "'" + THELIN + "'")
            DebugConsole.Debug_Printline (vbTab + "CurChar :" + "'" + CStr(ch) + "'")
            DebugConsole.Debug_Printline (vbTab + "Token: " + "'" + CStr(TOK) + "'")
        End If

        
        If s1 <> "" Then
            DebugConsole.Debug_Print (s1)
            P = True
        End If
        If s2 <> "" Then
            DebugConsole.Debug_Print (" : " + "'" + s2 + "'")
            P = True
        End If
        If s3 <> "" Then
            DebugConsole.Debug_Print (" : " + "'" + s3 + "'")
            P = True
        End If
        If P = True Then
            DebugConsole.Debug_Printline ""
        End If
    End If
End Sub

Private Function CaretLine(pos As Integer) As String
    If pos < 1 Then pos = 1
    CaretLine = Space$(pos - 1) & "^"
End Function


Private Function Underline(pos As Integer) As String
    If pos < 1 Then pos = 1
    Underline = Space$(pos - 1) & "^----------------"
End Function

