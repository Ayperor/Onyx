10 'A Startup program test... Onyx "onyx_home" /r from the command line.
20 Const True = -1
30 Const False = 0
40 Debug Trace On
50 TYPE FILEINFO
60 NAME AS STRING
70 SIZE AS INTEGER
80 END TYPE
90 DIM F AS FILEINFO
100 F.NAME="Chris"
110 F.SIZE=60
120 Print F.NAME;
130 Print " ";
130 Print F.SIZE
140 Dim A As String:Dim B As String:Dim C As String
150 A=SysVars("CurDir")
160 C=SysVars("AppPath")
170 If Ucase(Right(A,8))="EXAMPLES" Then
180 Print "We are already in examples..."
190 Else
200 Chdir "examples"
210 Print "we are now in Onyx\";
220 Print "Examples"
230 End If
240 'Clear 5000
250 End