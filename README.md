# Amber - a VBScript clone

> **VBScript is being retired and removed from future versions of Windows.**
> Amber exists because that leaves a lot of working automation with nowhere to
> go — and I want a better alternative ready *before* the plug is pulled. It runs
> the familiar VBScript language, but as a single self-contained native program,
> with no dependency on the Windows Script Host.

```vb
Dim fs, f : Set fs = New FileSystem
For Each f In fs.GetFolder(".").Files
    If f.Size > 1000000 Then Amber.Echo f.Name, FormatNumber(f.Size / 1048576, 1) & " MB"
Next
```

- **The whole language and function library**, checked line by line against the
  real thing: coercions, error numbers, `TypeName`, dates and numbers in your own
  regional settings, `On Error Resume Next`, classes, `Execute`, `GetRef`, ...
- **VBScript's own mistakes did not come along.** An error in `Class_Initialize` ends the script
  like any other, an array in a Dictionary can be changed, `ReadAll` takes an empty file, week
  numbers are right, and COM objects keep what they came from alive, so Illustrator does not crash.
  [The whole list](Tests/EXPECTED_DIFFS.md).
- **One executable, nothing to install.** No runtime, no DLLs, no COM needed.
- **COM still works** where COM is the point: `CreateObject("Excel.Application")`,
  events included.
- **More than VBScript had**: exact 64-bit integers, a `List`, console colours and
  single-key input, a real text window, mouse and keyboard automation, `Include`,
  and turning a script into an `.exe`.
- One C++17 source file, no dependencies, MIT licence.

## Porting a VBScript

Three replacements, and an old script runs:

| VBScript | Amber |
|---|---|
| `vbCrLf`, `vbYesNo`, `vbTextCompare`, ... | `aCrLf`, `aYesNo`, `aTextCompare`, ... (every constant: `vb` becomes `a`) |
| `WScript.Echo`, `WScript.Quit`, `WScript.Arguments`, ... | `Amber.Echo`, `Amber.Quit`, `Amber.Arguments`, ... |
| `CreateObject("Scripting.Dictionary")` | `New Dictionary` |
| `CreateObject("Scripting.FileSystemObject")` | `New FileSystem` |
| `CreateObject("WScript.Shell")` | `New Shell` |
| `CreateObject("VBScript.RegExp")` or `New RegExp` | `New RegExp` |

Everything else is still `CreateObject`, and goes to Windows: Excel, Word, Outlook,
Illustrator, ADO, MSXML, `Shell.Application`, `WScript.Network`, ... `GetObject`
works too, `winmgmts:` included, and so do events:
`Amber.CreateObject("Excel.Application", "xl_")` calls `Sub xl_SheetChange(sheet, target)`.
The object names in the left column also work through `CreateObject` for as long as
Windows still has them.

Coming from **Directive**? That was Amber's name until September 2026. In a `.ds` script, `Directive.`
becomes `Amber.`, the constants `dsCrLf`, `dsYesNo`, ... become `aCrLf`, `aYesNo`, ..., and the file is
an `.abs` file.

A script that works under VBScript works the same in Amber. What Amber does differently, because
VBScript gets it wrong or for another good reason, is listed in
[EXPECTED_DIFFS.md](Tests/EXPECTED_DIFFS.md). The two worth knowing:

- **Text files are UTF-8**, where VBScript writes the ANSI code page. Reading is
  automatic: UTF-8, UTF-16 and old ANSI files are all recognised, and appending
  keeps the encoding a file already has.
- **Whole numbers stay exact up to 64 bits**; VBScript changes to a Double above
  2,147,483,647.

## Running scripts

```
amber script.abs one two "three four"     run a file; the rest is Amber.Arguments
amber -e "Amber.Echo 6 * 7"               run a piece of code
amber -                                   read the script from standard input
amber --check script.abs                  check the syntax, run nothing
amber --build script.abs tool.exe         make a standalone program (see below)
amber --version
```

There are two hosts, like `cscript` and `wscript`:

| | `amber.exe` | `amberw.exe` |
|---|---|---|
| made for | terminals, pipes, scheduled jobs | double-clicking |
| `Amber.Echo` | the console | a message box; the console if it was started from one |
| `Amber.StdOut`, `StdErr`, `StdIn` | the console | the console or a redirection, if there is one |
| `MsgBox`, `InputBox` | a dialog | a dialog |

A script ends with exit code 0, with the number given to `Amber.Quit`, or with 1
after an error. (`cscript` ends with 0 after a runtime error, so a batch file or a
scheduled task never finds out.)

A console window that opens for a double-clicked script closes when the script is
done. End such a script with `Set con = New Console : con.KeepOpen`: that waits for
a key only when the window would otherwise disappear.

### Installing on Windows

Put `amber.exe`, `amberw.exe` and `template.abs` from [Install](Install) and the two
icons from [Icon](Icon) in `C:\Amber`, import `install.reg` as administrator and
restart Explorer. (`remove.reg` undoes it.) That gives `.abs` files an icon, a double-click,
drag and drop (dropped files become `Amber.Arguments`), a *New* menu entry and
right-click commands. The paths in the `.reg` file are plain text; change them if you
want another folder or another editor.

The programs are not signed, so Windows may warn when you start a downloaded copy
(*More info*, *Run anyway*). `Help/MANIFEST.txt` has the SHA-256 of every file, and
[building them yourself](#building-amber) takes one command each.

## What Amber adds

```vb
Include "lib/strutil.abs"                      ' other files, at parse time, each once

Dim l : Set l = New List                       ' a list that sorts, inserts and searches
l.Add 3, 1, 2 : l.Sort

Dim c : Set c = New Console                    ' colours, cursor, single keys
c.WriteLine " BUILD PASSED ", aBrightWhite, aGreen
If c.ReadKey = "{ESC}" Then Amber.Quit

Dim w : Set w = New TextWindow                 ' a window with Unicode text and input
w.WriteLine "Hello, " & w.Prompt("Your name? ")

Dim k : Set k = New Keyboard                   ' and Mouse, Screen, Clipboard, Sound
k.Send "^a{DEL}Hello{ENTER}"

Amber.Echo 9007199254740992 + 1                ' 9007199254740993, not 9.00719925474099E+15
```

Everything is described in [API_REFERENCE.md](Help/API_REFERENCE.md), and shown in
[Examples](Examples): twenty small scripts, numbered from `01_hello.abs` to
`20_textwindow.abs`.

`Include` looks relative to the file that contains it. If the folder it names does not
exist, it looks next to that file, so a set of scripts keeps working when it was
unpacked into one folder.

### A script as a program

```
amber --build report.abs report.exe --icon report.ico
amber --build report.abs report.exe --gui
```

The result is a copy of the interpreter with your script inside, included files and
all. It runs on any 64-bit Windows PC, takes command-line arguments, and `--gui`
leaves out the console window. The icon can be changed afterwards with any resource
editor. The script is stored as plain text: this packages a script, it does not hide
it. Both `amber.exe` and `amberw.exe` have to be in the same folder, because `--gui`
decides which one is copied.

## Building Amber

One file, `Source/amber.cpp`, and no build system. It is C++17 and compiles just as well
as C++20 or C++23. In the `Source` folder:

```sh
# Linux, macOS
g++ -std=c++17 -O2 amber.cpp -o amber

# Windows, MinGW-w64 (static, so the result needs no DLLs)
g++ -std=c++17 -O2 -s -static amber.cpp -o amber.exe -Wl,--stack,16777216 -lole32 -loleaut32 -luuid -lwinmm -lgdi32 -luser32 -ladvapi32 -lshell32
g++ -std=c++17 -O2 -s -static -DAMBER_GUI amber.cpp -o amberw.exe -mwindows -Wl,--stack,16777216 -lole32 -loleaut32 -luuid -lwinmm -lgdi32 -luser32 -ladvapi32 -lshell32

# Windows, Visual C++ (x64 Native Tools prompt)
cl /std:c++17 /EHsc /O2 /utf-8 amber.cpp /Fe:amber.exe /link /STACK:16777216
cl /std:c++17 /EHsc /O2 /utf-8 /DAMBER_GUI amber.cpp /Fe:amberw.exe /link /STACK:16777216 /SUBSYSTEM:WINDOWS
```

The icon, the version information and the modern look of the dialogs come from
`amber.rc`, which is optional:

```sh
windres amber.rc -O coff -o amber.res      # then add amber.res to the g++ commands
rc amber.rc                                # then add amber.res to the cl commands
```

The released executables are made with MinGW-w64, and the Linux build is tested as well.
Visual C++ and macOS are meant to work but are not part of the release checks.

## When something goes wrong

Errors look like those of the Windows Script Host, with the script, the line, the
message and the familiar code:

```
Script:	C:\scripts\report.abs
Line:	3
Char:	1
Error:	Division by zero
Code:	800A000B
Source:	Amber runtime error
```

The code is `800A0000` plus the error number in hex, so 13 (type mismatch) is
`800A000D` and 424 (object required) is `800A01A8`. Syntax errors are found before
anything runs and come from the `Amber compilation error` source.

## Tests

`Tests/run_tests.cmd` (or `amber run_tests.abs`) runs everything and writes
`results.txt`:

- the `selftest_*.abs` scripts check the language, the objects and the Windows features by
  themselves, on any platform;
- `difftest*` and the other pairs run a `.vbs` under Microsoft's `cscript.exe` and the
  same script as `.abs` under Amber, and compare the output line by line.

`Tests/gui_check.cmd` shows every kind of window and asks whether it looks right.

If a script behaves differently from VBScript and it is not in EXPECTED_DIFFS.md, it
is a bug. Please report it with the smallest script that shows it.

## Limits

- **Windows only**: COM, the registry, shortcuts, special folders, `Mouse`, `Screen`,
  `Keyboard`, `Clipboard`, `TextWindow` and playing sound. On Linux and macOS those
  raise error 429; the language, files, processes, `RegExp`, `Console` and the rest
  work everywhere.
- **64-bit**: a COM object that only exists as a 32-bit DLL cannot be loaded, exactly
  as with the 64-bit `cscript.exe`. For those, build a 32-bit Amber: the same command
  with `i686-w64-mingw32-g++`.
- **`ChrB` does not exist**, and `LeftB`, `MidB` and `RightB` cannot cut a character in
  half. Text is text here, not bytes. (Binary data from a COM object works.)
- **Not for `.wsf`, `.vbe` or `.hta` files**: only plain scripts.
- **It is not a sandbox.** A script can do whatever you can do. Treat a script from a
  stranger like a program from a stranger.

## Licence

MIT. See [LICENSE](LICENSE).

VBScript, Windows and the names of other Microsoft products are trademarks of Microsoft.
Amber is not affiliated with Microsoft and contains no Microsoft code.
