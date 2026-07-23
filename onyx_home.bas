10 'A Startup program test... Onyx "onyx_home" /r from the command line.
20 Debug Trace On
30 Dim A As String:Dim B As String:Dim C As String
40 A=SysVars("CurDir")
50 C=SysVars("AppPath")
60 'Most functions only allow assignment.  If Right(A,8) is not yet supported.
70 B=Right(A,8)
80 If B="examples" Then
90 Print "We are already in examples..."
100 Else
110 Chdir "examples"
120 Print "We are now in...";
130 Chdir
140 End If
145 files "*.bas"
146 Clear 5000
150 End
