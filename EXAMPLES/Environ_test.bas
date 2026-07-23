10 Dim A As String:Dim B As String
20 'A="Chris"
30 B=Environ("Temp")
40 Print B
50 Environ "MyVar", "Chris"
60 A=Environ("MYVAR")
70 Print A
