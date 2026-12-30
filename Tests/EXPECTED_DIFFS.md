# What Amber does differently on purpose

Amber is checked against Microsoft's own VBScript: every `difftest*.vbs` in this folder runs
under `cscript.exe`, the matching `.abs` runs under Amber, and the output has to be the same,
line by line. This page lists the exceptions. **Anything else that differs is a bug worth
reporting.**

Run it all with `run_tests.cmd`, or with `amber.exe run_tests.abs`. It knows what differs on
purpose: those lines do not count, and are at the end of `results.txt` with the reason.

Two rules decide what Amber does:

1. **A script that works under VBScript has to work in Amber, and give the same.** That is why
   error numbers, rounding, the order of things and a good many oddities are the same.
2. **A mistake of VBScript is not copied.** Where it gives a wrong answer, loses something
   without a word, or stops where there is a perfectly good answer, Amber does better.

## 1. Mistakes of VBScript that Amber does not have

| | VBScript | Amber |
|---|---|---|
| an error in `Class_Initialize`, and no `On Error Resume Next` | it is shown, and then the script goes on with a half finished object | the script ends there, as after any other error |
| `If Not done Then`, with `done` still Empty | looking at `done` makes it 0, and that is how it prints | it stays Empty |
| `d("k")(0) = 9`, an array in a Dictionary | nothing happens, and nothing tells you | the array in the Dictionary changes. In a `List` and in a field of an object too |
| `q = Array(1, 2) : q = q(1)` | `q` is Empty | `q` is 2 |
| `If answer = 1`, with `answer` holding `"abc"` | error 13 | they are not equal. (`<` and `>` have no answer here, and stay error 13) |
| `TimeValue(0.5)` | 12:05 in the morning | noon |
| `DatePart("ww", #12/29/2003#, 2, 2)` | 53 | 1; the week number is right on every day of every year |
| `ReadAll` on an empty file | error 62 | an empty text |
| writing `Null` to a file, from a database for one | error 13 | an empty text, as in `"" & Null` |
| `Fix(-0.3)`, `Round(-0.5)`, `0 * -1` | `-0` | `0` |
| `WScript.Echo True` | `-1` | `True` |
| `StrReverse` of an emoji | its two halves, in the wrong order | the emoji |
| a deleted file: `f.Name`, `f.Path`, `f.ParentFolder` | error 53 | what they were. (`Size` and the dates are still an error) |
| `re.Replace(text, Nothing)`, or going on inside a `With` that failed | the script host crashes | an error |

## 2. COM objects keep the object they came from alive

VBScript lets go of the objects in between as soon as a statement is finished:

```vb
Set ca = txt.TextRange.CharacterAttributes      ' the TextRange is released here
ca.Size = 12                                    ' and needed here
```

Some programs cannot take that: under VBScript these two lines crash Illustrator. In Amber
each COM object holds on to the one it came from, and they work.

What an event procedure gives a `ByRef` parameter goes back to the object, so `Cancel = True` in
`xl_WorkbookBeforeClose` works. VBScript drops the answer. `Amber.ConnectObject` also accepts
objects that do not describe their events themselves, such as an ADO recordset.

## 3. Whole numbers stay exact above 2,147,483,647

VBScript goes from Integer to Long to Double. A Double stops holding whole numbers above 2^53.
Amber has one more step: Integer, Long, **LongLong**, Double.

| | VBScript | Amber |
|---|---|---|
| `TypeName(2147483648)` | `Double` | `LongLong` |
| `TypeName(2147483647 + 1)` | `Double` | `LongLong` |
| `9007199254740992 + 1` | `9.00719925474099E+15` | `9007199254740993` |
| `CStr(1000000000000000000)` | `1E+18` | `1000000000000000000` |
| `Hex(4000000000)`, `4000000000 \ 3`, `4000000000 And 255`, ... | error 6 | the answer |

A `bigint` from a database, which VBScript cannot read at all (error 458), works too.
The values are the same or more exact. The one thing to watch: a whole number of 16 digits or
more is written in full instead of as `1E+18`. `CDbl(x)` gives VBScript's form.

## 4. Text files are UTF-8

`CreateTextFile` and `OpenTextFile` write UTF-8 where VBScript writes the ANSI code page of the
PC, so that an accented letter means the same on every computer. Files without accents are
identical. With the *Unicode* option both write the same UTF-16.

Reading looks at the file itself: UTF-8, UTF-16 with its mark, and ANSI are recognised without
being told, and appending goes on in the encoding the file has. (VBScript shows a UTF-16 file as
`ÿþ` and separate characters unless you ask for *Unicode*.)

A program that insists on ANSI input is the case to look out for.

The console shows every character as well. `cscript` converts its output to the old console code
page and shows `?` for what is not in it, the euro sign for one.

## 5. The end of a script

- After an error the exit code is 1, also when `Amber.Timeout` stopped the script. `cscript` ends
  with 0, as if all went well, so a batch file or a scheduled task cannot tell.
- When the script itself is over, `Class_Terminate` can still use everything: make new objects, call
  `Amber.Quit`, keep itself alive. VBScript has begun to clear up by then; the same code gives an
  error there, or crashes.
- For a mistake inside `Execute`, `ExecuteGlobal` or `Eval` Amber gives the line and column within
  that text; VBScript says line 0. For a plain *Syntax error* it gives the place; VBScript says
  column 1.

## 6. Names, and English everywhere

- `ScriptEngine` is `"Amber"`, and errors come from `Amber runtime error` or
  `Amber compilation error`. `TypeName(Amber)` is `"Amber"`, the streams are `"TextStream"`, and the
  default title of a dialog is `Amber`.
- On a Dutch Windows `CStr(True)` is `"Waar"` in VBScript, and its error messages are Dutch. Amber
  says `"True"` on every PC and has its messages in English, so a script does the same everywhere.
  Numbers and dates do follow the regional settings, as in VBScript. The runner leaves the text of
  messages, and the words for True and False, out of the comparison.

## 7. A few more

- **Deleting a folder never follows a link.** `DeleteFolder` removes a junction or symbolic link
  inside the folder, and leaves alone what it points to. A whole drive is refused.
- **Dates of files in the other half of the year.** VBScript shows the date of a file with today's
  offset for daylight saving; in summer a file made in winter seems an hour off. Amber uses the
  offset of the date itself, as Explorer does.
- **There is no `ChrB`.** `ChrB(65)` is half a character in VBScript. Text in Amber is text, so
  `ChrB` raises an error, and so do `LeftB`, `MidB` and `RightB` when they would cut a character in
  half. `LenB`, `AscB` and `InStrB` are exact.
- **`(a*)*` in a pattern** leaves in its group what was matched last, as in JavaScript. In VBScript
  the group is empty.

## 8. More lenient

What VBScript refuses for no good reason simply works: a forgotten `Set`, `Round(1250, -2)`,
`TimeSerial(0, 0, 100000)`, copying a file to a folder without a `\` behind its name, and so on. The
complete list is at the end of the [reference](../Help/API_REFERENCE.md#more-lenient-than-vbscript).
No script that works under VBScript can notice. In a handful of senseless cases, such as
`Amber.StdIn.ReadLine(1)`, both give an error but not the same number.

## Where Amber does follow VBScript, although you might expect otherwise

Because scripts that work depend on it:

- With `On Error Resume Next`, an error in the first line of an `If`, a `Case` or a loop goes on with
  the next line, and that is the first line *inside*. `If Amber.Arguments(0) = "/?" Then` therefore
  shows the help when there are no arguments at all.
- With `On Error Resume Next`, an object is there after an error in its `Class_Initialize`: as far as
  it got, and with the error in `Err`. Without that statement the script ends at such an error.
- `-3 ^ 2` is 9: the sign comes first. Microsoft's manual says otherwise, but `-1 ^ n` works because
  of it.
- `"10" = 10` is True, but not with both in variables. Then text and number are never equal.
- With American settings `CDbl("1,5")` is 15: the comma separates thousands, wherever it is.
- Reading a missing key adds it to a Dictionary. Ask `Exists` first.
- What a `Sub` does to a `ByRef` parameter changes a variable or an array element, but not a field
  of an object or an item of a Dictionary.

## Outside Windows

Numbers, dates and text comparison come from Windows itself there, which is why they match
exactly. On Linux and macOS Amber has its own small table of regional settings, English month and
day names, and a 24-hour clock except for American English. The paired tests need Windows;
the self-tests run everywhere.
