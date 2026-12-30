# Amber — reference

Everything Amber has: the command line, statements, operators, functions, constants
and objects. Where nothing else is said it works as in VBScript, down to the error
numbers; what is only in Amber is marked **Amber**. Things that need Windows are
marked **Windows**; elsewhere they raise error 429.

`[x]` is an optional argument.

- [Command line](#command-line)
- [Language](#language)
- [Functions](#functions)
- [Values](#values): numbers, text, dates, comparing, regional settings
- [Constants](#constants)
- Objects: [Amber](#amber) · [Dictionary](#dictionary) · [List](#list) ·
  [RegExp](#regexp) · [FileSystem](#filesystem) · [TextStream](#textstream) ·
  [Shell](#shell) · [Console](#console) · [TextWindow](#textwindow) ·
  [Mouse](#mouse) · [Screen](#screen) · [Keyboard](#keyboard) ·
  [Clipboard](#clipboard) · [Sound](#sound) · [Err](#err)
- [COM](#com)
- [More lenient than VBScript](#more-lenient-than-vbscript)

## Command line

| | |
|---|---|
| `amber script.abs [args]` | run a script |
| `amber -e "code" [args]` | run a piece of code |
| `amber - [args]` | read the script from standard input |
| `amber --check script.abs` | check the syntax without running anything |
| `amber --build script.abs [out.exe] [--gui] [--icon file.ico]` | make a standalone program; without a name it gets the script's name |
| `amber --version`, `amber --help` | |

`amberw` takes the same. Exit codes: 0, the number given to `Amber.Quit`, or 1 after an
error; `--build` gives 2 when the program cannot be made.

Scripts may be UTF-8 (with or without a byte order mark), UTF-16 or ANSI.

A program made with `--build` contains the interpreter, the script and its included
files. On Windows the script is a resource (`RT_RCDATA`, `AMBERSCRIPT`), so the icon can
be changed later without harming it. All its command-line arguments go to the script.

## Language

- `Option Explicit`
- `Dim`, `Public`, `Private`, `Const`, `ReDim [Preserve]`, `Erase`
- `x = value`, `Set x = object`
- `If ... Then ... ElseIf ... Else ... End If`, also on one line
- `Select Case ... Case a, b ... Case Else ... End Select`
- `For i = a To b [Step c]`, `For Each x In y`, `Do [While|Until] ... Loop [While|Until]`,
  `While ... Wend`, `Exit For`, `Exit Do`
- `Sub`, `Function`, `ByRef` (the default), `ByVal`, `Call`, `Exit Sub`, `Exit Function`
- `Class` with fields, methods, `Property Get/Let/Set`, `Default`, `Private`,
  `Class_Initialize`, `Class_Terminate`, `Me`, `Exit Property`
- `With ... End With`, nested as well
- `On Error Resume Next`, `On Error GoTo 0`
- `Execute`, `ExecuteGlobal`, `Eval`, `GetRef`
- `#2020-03-15#`, `#3/15/2020 1:45 PM#`, `#13:45:00#`; month before day, whatever the locale
- `[any name at all]`: a name with spaces, or one that is also a keyword
- `Rem` and `'` for remarks, `:` between statements, `_` to continue a line

**Amber**

- `Include "file.abs"` at the top level: reads another file while parsing, so what it
  defines is known in the whole script. The path is relative to the file with the
  `Include`; each file is read once, and circular includes are harmless. Your own
  `Sub Include` takes precedence.
- `Mid(text, start[, length]) = value`: replaces part of a variable, as in Visual Basic.
- `Case Is > 5` and `Case 1 To 10`.

**Operators**, from strong to weak: `-x` (sign), `^`, `*` `/`, `\`, `Mod`, `+` `-`, `&`,
comparisons (`=` `<>` `<` `>` `<=` `>=` `Is`), `Not`, `And`, `Or`, `Xor`, `Eqv`, `Imp`.
The sign comes before the power, so `-3 ^ 2` is 9; `2 ^ 3 ^ 2` is 64.

An error in `Class_Initialize` ends the script, as any error does. With `On Error Resume Next` the
script goes on: `Err` has the error, and the object is there as far as it got.

`Class_Terminate` runs as soon as the last reference to an object is gone: on
`Set x = Nothing`, at the end of a procedure, or at the end of the script. Objects that
refer to each other in a circle get theirs at the end of the script. An error in it is
shown, and the script goes on.

Runaway recursion ends in error 28, *Out of stack space*, which `On Error` can catch.

## Functions

**Text** — `Len(s)`, `Left(s, n)`, `Right(s, n)`, `Mid(s, start[, n])`,
`InStr([start,] s, find[, compare])`, `InStrRev(s, find[, start[, compare]])`,
`Replace(s, find, with[, start[, count[, compare]]])`, `Split(s[, separator[, count[, compare]]])`,
`Join(array[, separator])`, `Filter(array, find[, include[, compare]])`, `UCase(s)`, `LCase(s)`,
`Trim(s)`, `LTrim(s)`, `RTrim(s)`, `Space(n)`, `String(n, character)`, `StrReverse(s)`,
`StrComp(a, b[, compare])`, `Asc(s)`, `AscW(s)`, `Chr(n)`, `ChrW(n)`, `Escape(s)`, `Unescape(s)`,
`LenB(s)`, `AscB(s)`, `InStrB(...)`, `LeftB(s, n)`, `RightB(s, n)`, `MidB(s, start[, n])`

**Conversion** — `CBool`, `CByte`, `CInt`, `CLng`, `CSng`, `CDbl`, `CCur`, `CDate`, `CStr`,
`CLngLng` (**Amber**: 64-bit), `Hex(n)`, `Oct(n)`

**Numbers** — `Abs`, `Sgn`, `Sqr`, `Exp`, `Log`, `Sin`, `Cos`, `Tan`, `Atn`, `Int`, `Fix`,
`Round(x[, decimals])` (-2 rounds to hundreds), `Rnd[(n)]`, `Randomize [n]`, `RGB(red, green, blue)`

**Date and time** — `Now`, `Date`, `Time`, `Timer`, `Year(d)`, `Month(d)`, `Day(d)`, `Hour(d)`,
`Minute(d)`, `Second(d)`, `Weekday(d[, first])`, `WeekdayName(n[, abbreviate[, first]])`,
`MonthName(n[, abbreviate])`, `DateSerial(y, m, d)`, `TimeSerial(h, m, s)`, `DateValue(d)`,
`TimeValue(d)`, `DateAdd(interval, n, d)`, `DateDiff(interval, d1, d2[, firstDay[, firstWeek]])`,
`DatePart(interval, d[, firstDay[, firstWeek]])`. Intervals: `yyyy` `q` `m` `y` `d` `w` `ww` `h` `n` `s`.

**Formatting** — `FormatNumber(x[, decimals[, leadingZero[, parentheses[, grouping]]]])`,
`FormatCurrency(...)`, `FormatPercent(...)`, `FormatDateTime(d[, format])` with 0 general,
1 long date, 2 short date, 3 long time, 4 hours and minutes on a 24-hour clock

**Arrays** — `Array(a, b, ...)`, `UBound(a[, dimension])`, `LBound(a[, dimension])`

**Types** — `TypeName(x)`, `VarType(x)`, `IsArray`, `IsDate`, `IsEmpty`, `IsNull`, `IsNumeric`,
`IsObject`

**Code** — `Eval(text)`, `Execute text`, `ExecuteGlobal text`, `GetRef(name)`

**Dialogs** — `MsgBox(text[, buttons[, title]])`, `InputBox(text[, title[, default[, x, y]]])`.
Real dialogs in both hosts on Windows; elsewhere they use the terminal. `InputBox` gives an
empty value when it is cancelled.

**The rest** — `CreateObject(name[, server])`, `GetObject([path][, name])`, `LoadPicture(file)`
(all **Windows**), `GetLocale()`, `SetLocale(id)`, `ScriptEngine()` (`"Amber"`),
`ScriptEngineMajorVersion()`, `ScriptEngineMinorVersion()`, `ScriptEngineBuildVersion()`

## Values

### Numbers

| Type | Range | Where it comes from |
|---|---|---|
| `Byte` | 0 to 255 | `CByte` |
| `Integer` | -32,768 to 32,767 | whole numbers that fit |
| `Long` | -2,147,483,648 to 2,147,483,647 | larger ones, `Len`, `InStr`, `UBound` |
| `LongLong` **Amber** | -9,223,372,036,854,775,808 to 9,223,372,036,854,775,807 | anything beyond `Long` |
| `Single`, `Double` | 7 and 15 digits | `CSng`; decimals, `/`, `^` |
| `Currency` | 4 decimals, exact | `CCur` |

A whole-number result that does not fit moves up to the next type by itself: `Integer`,
`Long`, `LongLong`, and only then `Double`. VBScript has no `LongLong` and goes to `Double`
after `Long`, which is no longer exact above 2^53. `\`, `Mod`, `Hex`, `Oct` and the logical
operators work on the full 64 bits.

`&HFF` and `&O17` are whole numbers; `&HFFFF` is -1 and `&HFFFF&` is 65535, as in VBScript.

`Rnd` gives the same sequence as VBScript for the same `Randomize`.

### Text

Text is Unicode. Positions and lengths count UTF-16 units, as in VBScript: an accented letter
is 1, an emoji is 2. `Asc` and `Chr` use the Windows code page, `AscW` and `ChrW` Unicode.
There is no `ChrB`, and the other `...B` functions cannot cut a character in half (error 5).

Binary data that comes from a COM object, such as the `responseBody` of a download, is a `Byte()`
array. It can be handed on to another object as it is, and taken apart with `LenB`, `LeftB`, `MidB`,
`RightB`, `InStrB` and `AscB`.

### Dates

`Date` is a type of its own: `TypeName(Now)` is `"Date"`, and `"Started: " & Now` shows a date
in your own format. A date plus a number is a date, a date minus a date is a number of days.

### Comparing

A literal in the script is converted to fit the other side; two variables are not:

```vb
Dim v, n : v = "10" : n = 10
v = 10          ' True:  the number is a literal, so the text is converted
v = n           ' False: text and number, both in variables
v > n           ' True:  text always comes after a number
"abc" = 1       ' False: a text that is no number does not equal one (VBScript: error 13)
"abc" > 1       ' error 13: there is no answer to this
```

`Null` makes a comparison `Null`, and `If` treats that as false. Text compares by character
code; `StrComp`, `InStr`, `Replace`, `Split`, `Filter` and `InStrRev` take `aTextCompare` to
ignore case.

### Regional settings

Numbers and dates are written and read with the regional settings of Windows. With a Belgian
setting `CStr(2.5)` is `2,5` and `CDbl("1.5")` is 15, because the point separates thousands.
`SetLocale(1033)` switches to American English, for files that another program has to read;
`SetLocale(0)` goes back. Outside Windows there is a built-in table: 1033, 2057, 1031, 1036,
1040, 1041, 1043, 2067, 3082.

## Constants

The VBScript constants, with `a` instead of `vb`:

- **Text** `aCr` `aLf` `aCrLf` `aNewLine` `aTab` `aNullChar` `aNullString` `aBack` `aFormFeed` `aVerticalTab`
- **Comparing** `aBinaryCompare` `aTextCompare` `aDatabaseCompare` · `aTrue` `aFalse` `aUseDefault`
- **MsgBox** `aOKOnly` `aOKCancel` `aAbortRetryIgnore` `aYesNoCancel` `aYesNo` `aRetryCancel` ·
  `aCritical` `aQuestion` `aExclamation` `aInformation` · `aDefaultButton1` ... `aDefaultButton4` ·
  `aApplicationModal` `aSystemModal` `aMsgBoxHelpButton` `aMsgBoxSetForeground` `aMsgBoxRight`
  `aMsgBoxRtlReading` · answers `aOK` `aCancel` `aAbort` `aRetry` `aIgnore` `aYes` `aNo`
- **Dates** `aSunday` ... `aSaturday` · `aUseSystem` `aUseSystemDayOfWeek` `aFirstJan1` `aFirstFourDays`
  `aFirstFullWeek` · `aGeneralDate` `aLongDate` `aShortDate` `aLongTime` `aShortTime`
- **VarType** `aEmpty` `aNull` `aInteger` `aLong` `aSingle` `aDouble` `aCurrency` `aDate` `aString`
  `aObject` `aError` `aBoolean` `aVariant` `aDataObject` `aDecimal` `aByte` `aArray`, and
  `aLongLong` **Amber**
- **Errors** `aObjectError`
- **Colours** `aBlack` `aRed` `aGreen` `aYellow` `aBlue` `aMagenta` `aCyan` `aWhite`: RGB values, as in
  VBScript. For [Console](#console) also `aGray` and `aBrightBlue` `aBrightGreen` `aBrightCyan`
  `aBrightRed` `aBrightMagenta` `aBrightYellow` `aBrightWhite` **Amber**

`Empty`, `Null`, `Nothing`, `True` and `False` are keywords.

## Amber

The host: what `WScript` is to VBScript. Always there.

| | |
|---|---|
| `Echo a, b, ...` | one line, with spaces in between: to the console, or in a message box (`amberw`) |
| `Arguments` | the command line after the script (below) |
| `StdOut`, `StdErr`, `StdIn` | the standard streams, see [TextStream](#textstream) |
| `Quit [code]` | ends the script; objects still get their `Class_Terminate` |
| `Sleep ms` | waits |
| `ScriptName`, `ScriptFullName` | the script's file name, without and with its folder |
| `ScriptPath` | the folder of the script **Amber** |
| `FullName`, `Path`, `Name`, `Version`, `BuildVersion` | about the interpreter itself |
| `Interactive` | False silences `Echo` and error messages |
| `Timeout` | ends the script after this many seconds; 0 is never |
| `CreateObject(name[, prefix])`, `GetObject(...)` | the same as the functions, with a prefix also for its events; see [COM](#com) |
| `ConnectObject object, prefix`, `DisconnectObject object` | the events of an object that exists already |

`Amber.Arguments(i)` counts from 0. `Count` (or `Length`), `For Each`, `Named` and `Unnamed` work as
in the Windows Script Host: with `/size:5 /flag+ report` on the command line,
`Amber.Arguments.Named("size")` is `"5"`, `Named("flag")` is `True`, `Named.Exists("x")` is `False`
and `Unnamed(0)` is `"report"`.

`Amber.Args` and `Amber.ScriptDir` are older names for `Arguments` and `ScriptPath`.

## Dictionary

`Set d = New Dictionary`

`Add key, item` · `Item(key)`, or just `d(key)` · `Exists(key)` · `Remove key` · `RemoveAll` · `Keys` ·
`Items` · `Count` · `Key(old) = new` · `CompareMode` (0 exact, 1 ignores case; only while it is empty) ·
`For Each` over the keys

`d("k") = Array(1, 2)` puts an array in it, and `d("k")(0) = 9` changes that one. **Amber** (In VBScript the
second does nothing at all.)

Keys keep their type: `1` and `"1"` are two keys, `1` and `1.0` one. Reading a key that is not there
adds it with an empty value, so ask `Exists` first. The order is the order of adding.

## List

**Amber** — `Set l = New List`

| | |
|---|---|
| `Add a, b, ...` | at the end (`Append` and `Push` do the same) |
| `Insert index, value` | |
| `Item(index)`, or just `l(index)` | read or change; the first is 0. `l(0)(2) = x` changes an array in the list |
| `Remove(value)` | the first one that is equal; False if there is none |
| `RemoveAt index`, `Clear` | |
| `Count`, `First`, `Last` | |
| `Contains(value)`, `IndexOf(value)` | -1 when it is not there |
| `Sort`, `Reverse`, `Swap i, j` | numbers before text; the sort is stable |
| `ToArray` | |
| `For Each` | |

## RegExp

`Set r = New RegExp`, then `Pattern`, `Global`, `IgnoreCase`, `MultiLine` · `Test(text)` ·
`Replace(text, with)`, where `$1` ... `$99`, `$&`, `` $` ``, `$'` and `$$` have their usual meaning ·
`Execute(text)`, which gives the matches: `Count`, `Item(i)`, `For Each`

A match has `Value`, `FirstIndex` (from 0), `Length` and `SubMatches`.

`with` can also be a function. It gets the match, its groups if the pattern has any, the place where it
starts and the whole text, and gives back what takes its place:

```vb
Function Twice(found, place, whole)
    Twice = found * 2
End Function
r.Pattern = "\d+"
Amber.Echo r.Replace("3 and 4", GetRef("Twice"))           ' 6 and 8, with r.Global = True
```

The pattern language is VBScript's: `\d \w \s \b`, classes, `* + ? {n,m}` and their lazy forms, groups,
`(?:...)`, `(?=...)`, `(?!...)`, back-references, `\xHH`, `\uHHHH`. There is no look-behind and there are
no named groups. A mistake in a pattern gives errors 5017 to 5021. A pattern that would take practically
forever is stopped with error 5017 or 28.

## FileSystem

`Set fs = New FileSystem` — the `Scripting.FileSystemObject`, without COM

| | |
|---|---|
| `FileExists(p)`, `FolderExists(p)`, `DriveExists(d)` | |
| `GetFile(p)`, `GetFolder(p)`, `GetDrive(d)`, `Drives` | objects, below |
| `GetSpecialFolder(n)` | 0 Windows, 1 System, 2 Temp |
| `CreateFolder(p)` | |
| `CreateTextFile(p[, overwrite[, unicode]])` | a [TextStream](#textstream) |
| `OpenTextFile(p[, mode[, create[, format]]])` | mode 1 read, 2 write, 8 append; format 0 normal, -1 UTF-16, -2 default |
| `CopyFile`, `MoveFile`, `DeleteFile`, `CopyFolder`, `MoveFolder`, `DeleteFolder` | `*` and `?` allowed in the last part of the source |
| `BuildPath(p, name)`, `GetAbsolutePathName(p)`, `GetParentFolderName(p)`, `GetFileName(p)`, `GetBaseName(p)`, `GetExtensionName(p)`, `GetDriveName(p)` | about names only; nothing has to exist |
| `GetTempName` | a name, not a file |
| `GetFileVersion(p)` | of a program or DLL **Windows** |
| `GetStandardStream(n)` | 0 in, 1 out, 2 error |

- **File**: `Name` (changing it renames), `Path`, `ShortName`, `ShortPath`, `Size`, `Type`, `Attributes`,
  `DateCreated`, `DateLastModified`, `DateLastAccessed`, `Drive`, `ParentFolder`, `Copy`, `Move`, `Delete`,
  `OpenAsTextStream([mode[, format]])`
- **Folder**: the same, and `Files`, `SubFolders`, `IsRootFolder`, `CreateTextFile`. `Files` and `SubFolders`
  have `Count`, `Item(name)` and `For Each`; `SubFolders.Add(name)` makes a folder.
- **Drive**: `DriveLetter`, `Path`, `RootFolder`, `DriveType`, `FileSystem`, `VolumeName`, `SerialNumber`,
  `ShareName`, `IsReady`, `TotalSize`, `FreeSpace`, `AvailableSpace`

A destination that ends in `\` is a folder to put things in; without it, it is the new name. A file also goes
into a folder that exists when there is no `\` behind its name. **Amber** The object of a file or folder that
is gone still knows its `Name`, `Path`, `Drive` and `ParentFolder`; the rest is an error.
Deleting a folder removes a junction or symbolic link inside it, never what the link points to. **Amber**
Outside Windows `\` in a path is read as `/`.

## TextStream

What `CreateTextFile`, `OpenTextFile`, `Exec` and the `Amber.Std...` streams give you.

Writing: `Write text`, `WriteLine [text]`, `WriteBlankLines n` · reading: `ReadLine`, `Read(n)`, `ReadAll`,
`Skip n`, `SkipLine`, `AtEndOfStream`, `AtEndOfLine` · both: `Line`, `Column`, `Close`

Reading past the end is error 62, so ask `AtEndOfStream` first. Only `ReadAll` is content with nothing and gives
an empty text; so `ReadAll` of an empty file simply works. **Amber** `Null` is written as an empty text. Writing to a stream that was opened for
reading, and the other way round, is error 54; using a closed one is error 91.

**Encoding.** Files are written as UTF-8 without a mark, or as UTF-16 when you ask for Unicode. Reading
recognises UTF-8, UTF-16 and, for older files, the ANSI code page. Appending goes on in the encoding the
file already has. VBScript writes ANSI.

## Shell

`Set sh = New Shell` — the `WScript.Shell`, without COM

| | |
|---|---|
| `Run(command[, windowStyle[, wait]])` | a program, a document or a web address; gives the exit code if it waits |
| `Exec(command)` | runs a program and talks to it: `StdOut`, `StdErr`, `StdIn`, `Status` (0 while it runs, then 1), `ExitCode`, `ProcessID`, `Terminate` |
| `Environment([scope])` | `"Process"`, `"System"` (the default), `"User"`, `"Volatile"`; `env("PATH")`, `env("X") = "y"`, `Remove`, `Count`, `For Each` |
| `ExpandEnvironmentStrings(text)` | |
| `CurrentDirectory` | read or change |
| `Popup(text[, seconds[, title[, type]]])` | a `MsgBox` that can close itself; gives -1 if it did |
| `RegRead(name)`, `RegWrite name, value[, type]`, `RegDelete name` | **Windows** `REG_SZ` (the default), `REG_EXPAND_SZ` (read as it is, `%names%` and all), `REG_DWORD`, `REG_BINARY`; a name that ends in `\` is the key itself. Writing `REG_MULTI_SZ` and `REG_BINARY` from an array, and reading `REG_QWORD` **Amber** |
| `SpecialFolders(name)` | **Windows** `Desktop`, `MyDocuments`, `AppData`, `StartMenu`, `Startup`, `SendTo`, `Fonts`, `AllUsersDesktop`, ...; also `Windows` and `System` **Amber** |
| `CreateShortcut(path)` | **Windows** a `.lnk` (`TargetPath`, `Arguments`, `WorkingDirectory`, `IconLocation`, `Description`, `WindowStyle`, `HotKey`) or a `.url` (`TargetPath`), then `Save` |
| `AppActivate(title)` | **Windows** a window by title or process id; False if there is none |
| `SendKeys keys` | **Windows** the same as `Send` of [Keyboard](#keyboard) |
| `LogEvent type, text` | **Windows** the Application event log |

## Console

**Amber** — `Set c = New Console`

| | |
|---|---|
| `Write text[, colour[, background]]`, `WriteLine ...` | the colours are for this text only |
| `Foreground`, `Background`, `Reset` | colours from here on; -1 is the console's own |
| `Cls`, `ClearLine` | |
| `MoveTo x, y`, `CursorX`, `CursorY`, `CursorVisible` | from 0 |
| `Width`, `Height` | in characters |
| `Title` | |
| `ReadKey` | waits for one key, without Enter |
| `Pause [text]` | *Press any key to continue . . .* |
| `KeepOpen [text]` | the same, but only when the window would close as soon as the script ends |
| `Attached` | is there a console at all? |

`ReadKey` gives a character (`"a"`, `"€"`), a name in braces (`"{ENTER}"`, `"{ESC}"`, `"{UP}"`, `"{F5}"`, ...)
or `"^a"` for Ctrl+A: just what `Keyboard.Send` takes. Without a console it gives `""`, and `Pause` and
`KeepOpen` do not wait, so a scheduled or redirected script never hangs. Colours and cursor movements
disappear when the output goes to a file.

Colours are the constants (`aRed`, `aBrightYellow`, ...), a console number from 0 to 15, or any RGB value,
which becomes the nearest console colour.

## TextWindow

**Amber**, **Windows** — `Set w = New TextWindow`: a window with an output pane, an input pane and a
*Submit* button. It opens at the first use and stays responsive while the script works.

| | |
|---|---|
| `Write a, b, ...`, `WriteLine a, b, ...`, `Clear`, `Text` | the output pane |
| `Prompt(text)`, `ReadLine`, `ReadAll` | wait until something is submitted |
| `InputText`, `ClearInput`, `HasInput` | the input pane; `HasInput` does not wait |
| `SubmitOnEnter` | True: Enter submits and Shift+Enter makes a new line. False (the default): Ctrl+Enter or the button submits |
| `ShowInput`, `EchoInput`, `WordWrap` | all True to begin with |
| `Title`, `Width`, `Height`, `FontName`, `FontSize` | |
| `Show`, `Hide`, `Activate`, `Close`, `Visible`, `IsClosed`, `WaitForClose` | |

If the user closes the window while the script waits for input, that is an error `On Error` can catch. The text
stays available afterwards, and `Show` opens the window again.

## Mouse

**Amber**, **Windows** — `Move x, y[, speed]` · `Click [button[, x, y[, count]]]` with `"left"`, `"right"` or
`"middle"` · `Down [button]`, `Up [button]` · `Wheel "up"` or `"down"[, clicks]` · `X`, `Y`, `GetPos` (both, in an
array)

## Screen

**Amber**, **Windows** — `Width`, `Height` in pixels · `PixelColor(x, y)`, as red-green-blue: `&HFF0000` is red

## Keyboard

**Amber**, **Windows** — `Send keys[, raw]` · `Type text` (as it is, no special keys) · `Down key`, `Up key`

In `Send`, `+` `^` `%` are Shift, Ctrl and Alt for the next key or a `(group)`, `~` is Enter, and names go in
braces: `{ENTER}` `{TAB}` `{ESC}` `{BACKSPACE}` `{DELETE}` `{INSERT}` `{HOME}` `{END}` `{PGUP}` `{PGDN}` `{UP}`
`{DOWN}` `{LEFT}` `{RIGHT}` `{SPACE}` `{F1}` ... `{F24}`. `{LEFT 5}` repeats; `{+}` `{^}` `{%}` `{~}` `{(}` `{{}` type the
character itself.

## Clipboard

**Amber**, **Windows** — `Set text` (True if it worked) · `Get` · `Clear`

## Sound

**Amber** — playing (**Windows**): `Play file[, wait]`, `Stop`, `Beep [frequency[, milliseconds]]`. Joining WAV files
(everywhere): `Create file`, `Append file` for each part, `Duration`, `Close`. The parts must have the same format.

## Err

`Number` (the default), `Description`, `Source`, `HelpFile`, `HelpContext`, `Clear`,
`Raise number[, source[, description[, helpFile[, helpContext]]]]`

Numbers are VBScript's. Errors from COM objects keep their own number, description and source.

## COM

**Windows** — `CreateObject("Excel.Application")`, `GetObject("winmgmts:")`, `GetObject(path)` and
`GetObject(, "Excel.Application")` work as in VBScript: default members, `ByRef` arguments, omitted arguments,
arrays, dates, currency, `For Each`, and a `GetRef` function as a callback.

- An Amber object or class instance can be handed to a COM object, and comes back as itself.
- Objects keep the object they came from alive. In VBScript `Set x = a.b.c` lets go of `b`, which some programs
  (Illustrator) do not survive.
- Amber is a 64-bit program, so it needs the 64-bit version of a component.
- An array keeps the first index the object gave it: `Range("A1:B2").Value` of Excel runs from `(1, 1)` to `(2, 2)`.

**Events.** Give the object a prefix, and it calls the procedures that begin with it:

```vb
Dim xl, done : done = False
Set xl = Amber.CreateObject("Excel.Application", "xl_")
xl.Visible = True : xl.Workbooks.Add
Do Until done : Amber.Sleep 100 : Loop                     ' events arrive while the script waits

Sub xl_SheetChange(sheet, target)
    Amber.Echo target.Address
End Sub
Sub xl_WorkbookBeforeClose(book, cancel)
    done = True
End Sub
```

`Amber.ConnectObject object, prefix` does the same for an object you have already, and `Amber.DisconnectObject object`
ends it. Events arrive during `Amber.Sleep`, while a dialog is open, and during a call to a COM object. As in VBScript
a procedure is only called when it has exactly as many parameters as the event. What it gives a `ByRef` parameter goes
back to the object, so `Cancel = True` works; VBScript loses that answer. **Amber**

## More lenient than VBScript

These are errors in VBScript and simply work in Amber. Do not rely on them in a script that has to run under
both.

- a forgotten `Set`: `x = New List` stores the list. An object with a value of its own still gives that value, as in
  VBScript: `x = file` is the path of the file, `x = rs("name")` the text. `Nothing` still is error 91, because
  scripts look at that, after `x = sheet.Cells.Find("abc")` for one
- an object of which the value is an object: what counts is the value of that one
- a property of a class with only a `Property Let` or only a `Property Set` takes an object either way
- any array can become something else: `a = Split(text)`, also after `Dim a(2)`
- `TimeValue(0.75)` and `DateValue(43831)`: a number is a date too. `TimeSerial(0, 0, 100000)`, `DateSerial(1900, 1, 43830)`:
  numbers above 32,767. `Round(1250, -2)`. `Err.Raise 70000`
- copying or moving a file to the name of a folder
- declaring a name twice with `Dim`; `Option Explicit` further down
- `Foo(a, b)` as a statement without `Call`, and `New X.Method` as a statement
- `Erase a, b`; names and sums in the bounds of `Dim` and in `Const`; `Const` in a class
- `If x Then Else`, and other statements with nothing in them; `Let x = 5` and `Next i`
- the constants can be names of your own: after `aDate = Split(d, "/")` that is a variable. VBScript
  does not allow it for its `vb` names, but scripts do have such names of their own.
- a procedure that `Execute` makes in a Sub can call itself and go to `GetRef`; a class made there stays
- words that VBScript reserves but does not use as names: `as`, `byte`, `type`, `event`, `single`, `static`, ...
- whole numbers above 2,147,483,647 with `\`, `Mod`, `Hex`, `Oct` and the logical operators, and in `DateAdd`
- the odd spaces that come along with code copied from a web page
- `d.Keys(0)` for `d.Keys()(0)`
- renaming a file or folder with `Name` when only the capitals change
- registry types and root names in small letters
