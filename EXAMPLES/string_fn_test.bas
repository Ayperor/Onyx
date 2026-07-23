5 REM Simple String function test
10 TRACE ON 
20 Dim RET as String
30 RET = THIS("Hello")
40 Print "Result: ";RET
50 Def FN THIS(n As String) As String
55 DumpVars
60 THIS=n
70 End FN 
