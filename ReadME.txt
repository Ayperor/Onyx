Onyx v1 - A Variant of BASIC (Interpreted)
Written in VB6 by me and help from gpt
Last Update: 6/4/2026

Onyx:
	handles UDT's,
	Arrays String, or Integer
	Def Sub, End Sub	-Subroutines
	Def Fn, End Fn 		-Functions
	Block If, then Else, End If and standard If 
	and so so much more... see help
	
No real time to document this right now... just spilled ice tea everywhere.  This is from the examples folder. which has many examples.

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
240 Clear 5000
250 End



5/25/2026

Lines can be broken by ":" so multiple statements can appear on a line.

A minimal GW BASIC interpreter, but also a test bed for my console and debugger.

Onyx began as Intrprtr... Intrprtr was a bad ripoff of TinyBASIC.  Very minimal like TinyBASIC, but didn't have the power of the 1973 version it was a copy of.

Onyx was created because I noticed the Jack Crenshaw cradle structure of the recursive decent parser and found it interesting.

I need just a few more little features.  CommandLine, ReadFile, WriteFile, UDT's and Array's as return values for functions.

11:00 AM 5/22/2026
*Major Milestone reached... As of this morning Onxy can run functions with the syntax Def Fn FunctionName(arg1,arg2,arg3) As intorstring.  I'm not sure why I went with Def Fn but it does set the syntax away from the VB syntax.

Example working Code:

10 TRACE ON 
20 Dim RET as String
30 RET = THIS("Hello")
40 Print "Result: ";RET
50 Def FN THIS(n As String) As String
60 THIS=n
70 End FN 

string_array_test.bas
10 DIM names(3) AS STRING
20 DIM i AS INTEGER
30 names(0) = "Alice"
40 names(1) = "Bob"
50 names(2) = "Charlie"
60 names(3) = "Delta"
70 FOR i = 0 TO 3
80     PRINT names(i)
90 NEXT i