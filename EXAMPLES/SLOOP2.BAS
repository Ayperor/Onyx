10 REM This is a little more diverse simple example using arrays and loops.
11 Dim MyName$
12 MyName$ = "SLOOP2"
20 Trace On
30 Dim mystrings(4) As String
40 Dim I As Integer
50 Dim A%
60 mystrings(0) = "A simple Loop example"
61 mystrings(1) = "Program EXECUTION Complete"
62 mystrings(2) = "Loading CHAINTEST.BAS"
63 mystrings(3) = "CHAINTEST.BAS"
70 PRINT mystrings(0)
80 REM Initialize our counter
90 A%=1
100 REM Statements to do in a simple loop.
110 PRINT "This is A% ";A%
120 REM Increment counter
130 A%=A%+1
140 REM Check conditions
150 IF A%<=10 THEN 110
160 PRINT mystrings(1)
170 PRINT mystrings(2)
180 CHAIN mystrings(3)

