5 'First we write the file. Shows Read/Write, FreeFile,for and exit For
10 Dim F As Integer:Dim G As Integer:Dim FileName As String
20 F=freefile():G=freefile():FileName="toRead.txt"
30 OPEN FileName FOR OUTPUT AS #F
40 PRINT #F, "This is a read/write test"
50 PRINT #F, "here is another Line"
60 CLOSE #F
70 OPEN FileName FOR INPUT AS #G
75 'Now we read the file
76 Dim I As Integer:Dim A$
80 FOR I=1 TO 9999
90 IF EOF(G) THEN EXIT FOR
100 LINE INPUT #G, A$
110 PRINT A$
120 NEXT I
130 CLOSE #G
