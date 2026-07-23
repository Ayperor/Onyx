10 'read_file_test reads itself, uses freefile, for loop, and exit for 
20 Dim Z As Integer
30 Z=freefile()
40 Open "read_file_test.bas" For Input As #Z
50 DIM A$
60 DIM I AS INTEGER 
70 FOR I = 1 TO 9999
80 If EOF(Z) Then Exit For
90 Line Input #Z, A$
100 PRINT A$
110 NEXT I
120 Close #Z
