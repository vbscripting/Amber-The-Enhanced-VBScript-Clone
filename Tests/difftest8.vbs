' difftest8.vbs

' Round 8 -- files that are open twice: what is allowed while a file is being read
' or written, and by whom. Scripts use this as a lock ("is another one running?").
' run_tests.abs runs this pair and compares the two; by hand it is
'   cscript //nologo difftest8.vbs > vbs8.txt
'   amber.exe difftest8.abs > abs8.txt
Option Explicit
Dim fso, tmp, f, a, b, x, how, i
Set fso = CreateObject("Scripting.FileSystemObject")
tmp = fso.GetSpecialFolder(2).Path & "\amber_difftest8"
If fso.FolderExists(tmp) Then fso.DeleteFolder tmp, True
fso.CreateFolder tmp
f = tmp & "\file.txt"

Sub Fresh
    Dim t
    Set t = fso.CreateTextFile(f, True)
    t.Write "one" & vbCrLf & "two" & vbCrLf
    t.Close
End Sub
Sub T(what, code)
    Dim r, n
    r = "" : a = Empty : b = Empty
    Fresh
    On Error Resume Next
    Err.Clear
    Execute code
    n = Err.Number
    Err.Clear
    a.Close
    b.Close
    Err.Clear
    On Error GoTo 0
    WScript.Echo what & "  ->  error " & n & " [" & Replace(r, vbCrLf, "|") & "]"
End Sub

WScript.Echo "=== opened as the first, then as the second ==="
For Each x In Array("fso.OpenTextFile(f, 1)", "fso.OpenTextFile(f, 2)", "fso.OpenTextFile(f, 8)", "fso.CreateTextFile(f, True)", "fso.GetFile(f).OpenAsTextStream(1)", "fso.GetFile(f).OpenAsTextStream(2)")
    For Each how In Array("fso.OpenTextFile(f, 1)", "fso.OpenTextFile(f, 2)", "fso.OpenTextFile(f, 8)", "fso.CreateTextFile(f, True)", "fso.GetFile(f).OpenAsTextStream(8)")
        T x & " then " & how, "Set a = " & x & " : r = ""first "" : Set b = " & how & " : r = r & ""second"""
    Next
Next
WScript.Echo "=== done to an open file ==="
For Each x In Array("1", "2", "8")
    For Each how In Array("fso.DeleteFile f", "fso.DeleteFile f, True", "fso.MoveFile f, f & ""2"" : fso.MoveFile f & ""2"", f", "fso.CopyFile f, f & ""3""", "fso.CopyFile f & ""3"", f", "fso.GetFile(f).Name = ""n.txt"" : fso.GetFile(tmp & ""\n.txt"").Name = ""file.txt""", "r = r & fso.GetFile(f).Size", "fso.GetFile(f).Attributes = 0", "r = r & fso.FileExists(f)", "fso.MoveFolder tmp, tmp & ""x"" : fso.MoveFolder tmp & ""x"", tmp")
        T "open for " & x & ", " & how, "Set a = fso.OpenTextFile(f, " & x & ") : r = ""open "" : " & how & " : r = r & "" done"""
    Next
Next
WScript.Echo "=== what a reader sees of what a writer does ==="
T "written, not closed", "Set a = fso.OpenTextFile(f, 8) : a.Write ""three"" : Set b = fso.OpenTextFile(f, 1) : r = b.ReadAll"
T "written a lot, not closed", "Set a = fso.OpenTextFile(f, 8) : a.Write String(100000, ""x"") : Set b = fso.OpenTextFile(f, 1) : r = Len(b.ReadAll)"
T "size while open", "Set a = fso.OpenTextFile(f, 2) : a.Write ""12345"" : r = fso.GetFile(f).Size"
T "reader opened before the writing", "Set b = fso.OpenTextFile(f, 1) : r = b.ReadLine : Set a = fso.OpenTextFile(f, 8) : a.WriteLine ""three"" : a.Close : r = r & b.ReadAll"
T "reader at the end, then more is written", "Set b = fso.OpenTextFile(f, 1) : r = Len(b.ReadAll) & b.AtEndOfStream : Set a = fso.OpenTextFile(f, 8) : a.WriteLine ""three"" : a.Close : r = r & b.AtEndOfStream & b.ReadLine"
T "read, then emptied by another", "Set b = fso.OpenTextFile(f, 1) : r = b.ReadLine : Set a = fso.OpenTextFile(f, 2) : a.Close : r = r & b.AtEndOfStream & b.ReadLine"
T "overwritten by a copy", "Set b = fso.OpenTextFile(f, 1) : r = b.ReadLine : fso.CopyFile WScript.ScriptFullName, f : r = r & b.ReadLine"
WScript.Echo "=== released ==="
T "closed", "Set a = fso.OpenTextFile(f, 2) : a.Close : Set b = fso.OpenTextFile(f, 2) : r = ""second"""
T "set to Nothing", "Set a = fso.OpenTextFile(f, 2) : Set a = Nothing : Set b = fso.OpenTextFile(f, 2) : r = ""second"""
T "variable overwritten", "Set a = fso.OpenTextFile(f, 2) : a = 5 : Set b = fso.OpenTextFile(f, 2) : r = ""second"""
T "never assigned", "fso.OpenTextFile(f, 2).Write ""x"" : Set b = fso.OpenTextFile(f, 2) : r = ""second"""
T "never assigned, same statement gone", "fso.CreateTextFile f : fso.DeleteFile f : r = ""deleted"""
fso.DeleteFolder tmp, True
WScript.Echo "cleaned up " & CStr(Not fso.FolderExists(tmp))
