5 REM A more advanced function test.  Untested.
9 Trace ON
10 Dim iRL AS INTEGER
20 Dim sH AS STRING
30 Dim ohHell AS STRING
40 sH = "Hello"
50 iRL = 4
60 ohHell = LEFT(sH,iRL)
70 Print ohHell
80 rem Removing this line
100 DEF FN LEFT(ss AS STRING, iL AS INTEGER) AS STRING
110 LEFT = MID(ss,1,iL)
120 END FN
