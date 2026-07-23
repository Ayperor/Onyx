# **Onyx BASIC Dialect — Command & Syntax Reference**

(incomplete command & Syntax Reference, plus Libre office kind of screwed up from odt, to md)

## **Overview**

Onyx is an interesting conglomeration of language... I didn't want to create a rip off of one particular version of Basic... but I wanted Basic so instead I created a BASIC language syntax spanning 3 to 4 decades of changes but built brand new in 2026.  A gwBASIC line oriented REPL complete with tracing, Subs and Functions, strongly typed variables.  Supports array's, and UDT's.  This was a planned project, but a planned project with no true constraints.

**Help**…  The help is based on QB help.  This document speaks to syntax reference, but is incomplete in that way.  The help is a much more complete representation of the language.

## Design

![](mix.png)

The design of the project seems… simple.  This was intentional as this really started out as an experiment.  The core of the parser still reflects a ported version of a tiny basic interpreter capable of a really watered down version of tiny basic.  It was clever, so I started playing with it and before long it became this.  I kept everything as modules as I went because I kept thinking, yes I’m committing to Visual Basic 6 working on this but if I keep it simple enough it shouldn’t be too hard to bring it over to C89 later… so that has been the constant rule working on it.

I was originally enjoying the back to gwBASIC feel of it, then realized that there are reasons we don't use gwBASIC today, so some Qbasic syntax, Visual Basic, was introduced, and being built in Visual Basic the runtime was so easy that it just kinda kept expanding into QB/VB direction but with line numbers.  So think of it as VB with line numbers and you're closer to the truth.

The REPL... I can't get used to saying that... I mean really, it doesn't roll off the tongue and since it was introduced with gwBasic first, it shouldn't really the "gwBasic shell"? Anyhow... I'll use it's modernized name...  Everything in the REPL can be executed in the language and vice versa so if you type the old qb 'files' statement, it works in the programs and the REPL.  Onyx supports ':' as a newline character so you can type a whole bunch of stuff right into the interface.  Or you can just number what you do... 10 Print "welcome to my program" and that line will be stored in the array of statements which you can then list, using oddly enough 'list'.  Since Onyx is so integrated into the DebugConsole API, you can also just type edit "myfile.bas" and the editor tab of the debug console will get you started.  You can write programs without line numbers, load will automatically assign line numbers.  However, anything like Goto is expecting a line number so it's probably not a best practice thing.

Quick Start: files (or) files .\\examples\\ will show you what's going on in the directory... chdir (by itself will print the working directory or you can use it to change directories)

so... Load "MyFile" will load MyFile.bas or Load "MyFile.bas" does the same thing.  Save works the same way Save "MyFile", or Save "MyFile.bas" and whatever would come up under LIST is saved to disk.  I already mentioned you can use edit "MyFile" as well... what's nice, is you have syntax highlighting with it.

10 Dim myInt As Integer:Dim myString As String

20 ... (each line is entered into memory... make sure you do a New before you start or you're just overwriting what you have in memory)  list tells you what you have...

we support load, chain, save, color, locate as the debug console api provides color, locate and other screen functions and the program does the rest.

To complicate things further VB6 doesn't have a native command prompt so I dusted off my debug console project, enhanced it a bit, and it became the console of the program.  So to compile Onyx, you do indeed need my debug Console.  It's not only critical for io, it has a lot of api Onyx depends on.  I'm not sure I'm putting both versions on Github but it comes in two varieties.  VB6 and VB.NET.

This is a line-oriented BASIC-style interpreter supporting:

- Integer and string variables

- Arrays

- UDTs

- Control flow (`IF`, `FOR/NEXT`, `GOTO`, `GOSUB`)

- File I/O (`LOAD`, `SAVE`)

- Console output/input (`PRINT`, `INPUT`, `LOCATE`)

- Debug tools (`DEBUG`, `TRACE`)

- Immediate execution and line-numbered programs

# **Core Program Structure**

## **Program Storage**

- Program lines are stored in:

```
PGM(1 To 1999) which can be altered by using clear 10000 for example\\\`
```

- Each line format:

```
\\\<line number\\\> \\\<statement\\\>
```

- Lines may be:

  - stored program lines

  - immediate execution lines (no number)

# **Variables**

## **Types**

```
INTEGER  → varType = 0      
      
STRING   → varType = 1
```

## **Declaration**

```
DIM name AS INTEGER      
      
DIM name AS STRING
```

## **Arrays**

```
DIM name(10) AS INTEGER      
      
DIM name(10) AS STRING
```

- Index range: `0 → arraySize`

- Bounds are enforced

## **Variable Assignment**

```
A = 10      
      
B = A + 5      
      
S = "HELLO"
```

## **Array Assignment**

```
A(3) = 99      
      
S(2) = "TEXT"
```

## **Variable Access Rules**

- Strings cannot be used in numeric expressions

- Integers cannot be used in string expressions

- The above rules will be changed later

# **Expressions**

## **Numeric Operators**

```
+  -  \\\\\\\\\\\\\\\*  /      
      
=  \\\\\\\\\\\\\\\<  \\\\\\\\\\\\\\\>  \\\\\\\\\\\\\\\<\\\\\\\\\\\\\\\>  \\\\\\\\\\\\\\\<=  \\\\\\\\\\\\\\\>=
```

## **String Concatenation**

```
"HELLO" + "WORLD"
```

## **Parentheses**

```
( A + B ) \\\\\\\\\\\\\\\* 2
```

# **Built-in Functions**

## **LEN**

```
LEN(string)
```

## **MID**

```
MID(string, start, length)      
      
MID(string, start)
```

## **CHR**

```
CHR(code)
```

# **Control Flow**

## **IF Statement**

```
IF expression THEN 100      
      
IF expression THEN PRINT A
```

- If false → skip to end of line

- If true:

  - numeric target → `GOTO`

  - otherwise → execute command

## **GOTO**

```
GOTO 100
```

## **FOR / NEXT**

### **Syntax**

```
FOR i = 1 TO 10      
      
FOR i = 1 TO 10 STEP 2      
      
NEXT i
```

### **Behavior**

- Supports STEP (positive/negative)

- Loop state stored in internal stack:

  - `FORVAR`

  - `FORLIMIT`

  - `FORSTEP`

  - `FORSTACK`

## **EXIT FOR**

```
EXIT FOR
```

### **Behavior**

- Skips forward to matching `NEXT`

- Pops FOR stack entry

- Resumes execution after NEXT

## **GOSUB / RETURN**

### **Syntax**

```
GOSUB 100      
      
RETURN
```

### **Behavior**

- Stores return line in stack

- Supports nested calls (100 depth max)

# **Input / Output**

## **PRINT**

```
PRINT A, B; "TEXT"
```

- Supports:

  - strings

  - numeric expressions

  - variables

  - functions

- Separators:

  - `,` → tab-like separation

  - `;` → no newline

## **INPUT**

```
INPUT A      
      
INPUT "PROMPT", A
```

- Reads line input

- Converts based on variable type

## **LOCATE**

```
LOCATE y      
      
LOCATE y, x
```

- Moves console cursor

# **Program Control Commands**

## **RUN**

```
RUN
```

- Clears variables

- Starts execution at line 1

## **NEW**

```
NEW
```

- Clears program and variables

## **LIST**

```
LIST
```

- Prints program to console

## **LLIST**

```
LLIST
```

- Prints program to printer (LPT1)

## **SAVE**

```
SAVE "file.bas"      
      
SAVE filenameVar
```

- Writes program lines to disk

## **LOAD**

```
LOAD "file.bas"      
      
LOAD filenameVar
```

- Loads program into memory

- Auto-adds `.bas` if missing

- Detects numbered/unumbered files

## **CHAIN**

```
CHAIN "file.bas"
```

- Loads program

- Keeps variables intact

## **HELP**

```
HELP
```

- Prints command reference

## **QUIT / SYSTEM**

```
QUIT      
      
SYSTEM
```

- Exits interpreter

# **Debugging**

## **DEBUG**

```
DEBUG expression
```

- Prints to debug console

## **TRACE**

```
TRACE ON      
      
TRACE OFF      
      
TRACE
```

- Toggles execution tracing

# **Error Handling**

- `ERRORS` flag stops execution

- `BPRINT` outputs runtime errors

- Common errors:

  - Syntax mismatch

  - Missing THEN

  - Array out of range

  - Stack overflow (FOR/GOSUB)

# **Internal Execution Model (Important Context)**

- `DOCMD` dispatches commands

- `INITGETSYM` resets parsing state for a line

- `GETSYM` tokenizes input stream

- `PGM()` holds program memory

Execution is:

```
Line → INITGETSYM → GETSYM → DOCMD → Statement → return
```

# **Notes / Constraints**

- Max program lines: 1999

- Max variable table: 100 named variables

- FOR stack depth: 100

- GOSUB stack depth: 100

# Adding functions using DEF FN syntax

100 DEF FN LEFT(ss AS STRING, iI AS INTEGER) AS STRING  
110    LEFT = MID(ss,1,iI)  
120 END FN

# **Still Needed**

## **1. Local variable scope isolation**

Right now:

```
DEF FN TEST(A AS INTEGER) AS INTEGER
```

creates variables in the global `Variables()` table.

So:

- parameters overwrite globals

- recursive calls will corrupt state

- nested function calls will corrupt parameters

You need either:

- local variable stack frames  
OR

- save/restore overwritten variables

Right now your implementation is effectively:

```
GLOBAL VARIABLES PRETENDING TO BE LOCALS
```

It’ll work for simple tests, but break under recursion/nesting.

# **2. Skip function bodies during RUN**

Critical.

When program execution hits:

```
100 DEF FN LEFT(...)      
      
110 ...      
      
120 END FN
```

your interpreter must NOT execute lines 110–120 during normal RUN.

You need:

```
If MATCH("DEF") Then      
      
    If MATCH("FN") Then      
      
        Call SKIPFUNCTIONBODY      
      
        GoTo AGAIN      
      
    End If      
      
End If
```

Otherwise functions execute like normal program code.

# **3. SKIPFUNCTIONBODY helper**

Needed immediately.

Example:

```
Sub SKIPFUNCTIONBODY()      
      
    Dim depth As Integer      
      
    depth = 0      
      
    Do      
      
        If TOK = "" Then      
      
            Call INITGETSYM(CURLINE + 1)      
      
        End If      
      
        If MATCH("DEF") Then      
      
            If MATCH("FN") Then      
      
                depth = depth + 1      
      
            End If      
      
        End If      
      
        If MATCH("END") Then      
      
            If MATCH("FN") Then      
      
                If depth = 0 Then Exit Sub      
      
                depth = depth - 1      
      
            End If      
      
        End If      
      
        Call SKIPTOEOL      
      
    Loop      
      
End Sub
```

# **4. Function registration pass**

Right now functions only exist if execution reaches the DEF FN line.

You eventually want:

- LOAD

- scan program

- register all functions immediately

Otherwise:

```
10 PRINT LEFT$("ABC",2)      
      
100 DEF FN LEFT$...
```

fails because function isn’t registered yet.

So later:

```
ScanFunctions()
```

after LOAD/RUN.

# **5. RETURN expression support (recommended)**

Right now:

```
LEFT = "AB"      
      
RETURN
```

works.

Cleaner:

```
RETURN "AB"
```

or

```
RETURN X + 1
```

Then:

- no magic function-name variable needed

- cleaner recursion

- cleaner internals

But optional for now.

# **6. Built-in function dispatch layer**

Eventually:

```
MID()      
      
CHR()      
      
LEN()      
      
GETFILES()
```

should all become:

```
CallBuiltinFunction()
```

same engine as user functions.

That’s your long-term architecture.

# **7. Dynamic arrays**

Required for:

```
DIM Files() AS STRING      
      
Files = GETFILES("\\\\\\\\\\\\\\\*.BAS")
```

because currently arrays require fixed size.

You need:

```
isDynamicArray
```

plus:

```
ReDim Preserve
```

support internally.

# **8. Array assignment semantics**

This does NOT work yet:

```
Files = GETFILES("\\\\\\\\\\\\\\\*.BAS")
```

because `IDSTMT` only supports:

- scalar assignment

- indexed array assignment

NOT:

```
whole-array replacement
```

You still need:

- array copy support

- array-return support

- dynamic allocation support

That’s the big remaining GETFILES piece.

# **Immediate Priority Order**

1. Skip DEF FN bodies during RUN

2. Function registration scan

3. Local scope preservation

4. RETURN expression syntax

5. Dynamic arrays

6. Whole-array assignment

