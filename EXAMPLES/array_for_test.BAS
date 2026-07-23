5 REM Array manipulated by for loop, foreward and backwards test.
10 DIM StrN(10) AS STRING
20 StrN(2)="HELLO"
30 PRINT StrN(2)+" WORLD"
40 PRINT LEN(StrN(2))
50 Dim intI As Integer
60 For intI = 1 To 10
70 Print intI
80 Next intI
90 For intI = intI To 1 Step -1
100 Print intI
110 Next intI
