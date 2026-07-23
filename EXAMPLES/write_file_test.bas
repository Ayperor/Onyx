10 'It just writes a file...
20 Dim F As Integer:F=freefile()
30 OPEN "test.txt" FOR OUTPUT AS #F
40 PRINT #F, "Hello World"
50 PRINT #F, "Another Line"
60 CLOSE #F
