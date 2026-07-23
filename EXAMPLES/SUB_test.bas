5 Dim D As Integer
6 D=7
10 Def Sub TestSub(A As Integer, B As Integer)
20 Dim C As Integer
30 C = A + B
40 Print "INSIDE SUB"
45 Print "D=";D                                                         
50 Print C
60 End Sub
65 DIM A As Integer
70 Dim B As Integer
75 A=10:B=20
80 'Ready to run Call
90 Print "BEFORE CALL"
100 TestSub(A,B)
110 Print "AFTER CALL"
120 Print "D=";D
