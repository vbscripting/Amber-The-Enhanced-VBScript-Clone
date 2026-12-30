' difftest11.vbs

' Round 11 -- files, folders, streams, the registry and COM objects: the spelling of
' paths, empty names, separators at the end, reading a file that is still growing,
' what RegWrite makes of a value, and what TypeName says.
' It makes a folder in the temporary folder and a key under HKCU\Software, and
' removes both again.
' run_tests.abs runs this pair and compares the two; by hand it is
'   cscript //nologo difftest11.vbs > vbs11.txt
'   amber.exe difftest11.abs > abs11.txt
Option Explicit
Dim fso, sh, d, k, x, y, i, j, w, tmp, grow, a, b, line
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
Set d = CreateObject("Scripting.Dictionary")
Dim re : Set re = New RegExp

Sub T(e)
    Dim r, n
    On Error Resume Next
    Err.Clear
    r = Eval(e)
    n = Err.Number
    On Error GoTo 0
    Report e, r, n
End Sub
Sub S(code)
    Dim r, n
    On Error Resume Next
    Err.Clear
    Execute code
    n = Err.Number
    On Error GoTo 0
    Report code, r, n
End Sub
' Where Amber does something else on purpose: mostly things that VBScript refuses.
Sub OnPurpose(code)
    Dim r, n
    On Error Resume Next
    Err.Clear
    Execute code
    n = Err.Number
    On Error GoTo 0
    Report "(on purpose) " & code, r, n
End Sub
Sub Report(what, r, n)
    Dim t
    If n <> 0 Then
        WScript.Echo what & "  ->  error " & n
    Else
        t = "?"
        On Error Resume Next
        t = Show(r)
        On Error GoTo 0
        WScript.Echo what & "  ->  " & TypeName(r) & " [" & t & "]"
    End If
End Sub
Function Show(v)
    Dim i, c, x, p
    If IsArray(v) Then
        p = ""
        For i = 0 To UBound(v)
            If i > 0 Then p = p & "; "
            p = p & Show(v(i))
        Next
        Show = "{" & p & "}"
    ElseIf IsNull(v) Then
        Show = "Null"
    ElseIf IsObject(v) Then
        Show = "object"
    Else
        x = "?" : p = ""
        On Error Resume Next
        x = CStr(v)
        On Error GoTo 0
        For i = 1 To Len(x)
            c = AscW(Mid(x, i, 1))
            If c < 32 Or c > 126 Then p = p & "<" & Hex(c) & ">" Else p = p & Mid(x, i, 1)
        Next
        Show = p
    End If
End Function
Sub Title(x)
    WScript.Echo ""
    WScript.Echo "=== " & x & " ==="
End Sub

Title "the spelling of paths"
For Each k In Array("c:\windows\SYSTEM32\DRIVERS\etc\HOSTS", "C:\Windows\explorer.exe", "c:\WINDOWS\system32\Notepad.EXE", "\windows\explorer.exe", "c:\windows\.\system32\..\EXPLORER.exe")
    T "fso.GetFile(""" & k & """).Path"
    T "fso.GetFile(""" & k & """)"
    T "fso.GetFile(""" & k & """).Name"
    T "fso.GetFile(""" & k & """).ParentFolder.Path"
    T "fso.GetFile(""" & k & """).ParentFolder.Name"
    T "fso.GetFile(""" & k & """).ParentFolder.ParentFolder.Path"
    T "fso.GetFile(""" & k & """).Drive.Path"
    T "fso.GetFile(""" & k & """).ShortPath"
    T "fso.GetFile(""" & k & """).ShortName"
    T "fso.GetAbsolutePathName(""" & k & """)"
Next
For Each k In Array("c:\windows\SYSTEM32", "c:\PROGRA~1", "c:\", "C:", "c:\users\PUBLIC\", "\", "\Windows", "c:\windows\..\WINDOWS")
    T "fso.GetFolder(""" & k & """).Path"
    T "fso.GetFolder(""" & k & """).Name"
    T "fso.GetFolder(""" & k & """).Drive.Path"
    T "fso.GetFolder(""" & k & """).Drive.DriveLetter"
    T "fso.GetFolder(""" & k & """).Drive.RootFolder.Path"
    T "fso.GetFolder(""" & k & """).IsRootFolder"
    T "fso.GetFolder(""" & k & """).ParentFolder"
    T "fso.GetFolder(""" & k & """).ShortPath"
    T "fso.GetFolder(""" & k & """).ShortName"
    T "fso.GetAbsolutePathName(""" & k & """)"
Next
For Each k In Array("c:\windows\", "c:\a\", "c:\a\b..", "c:\a.\b", "c:\a \b", "c:\..", "c:\...", "a", ".", "..", "", " c:\a", "c:\a?b", "c:\a*", "c:a", "//srv/share/a", "\\srv\share\..\..\x", "\\?\c:\x\..\y", "\\.\c:", "nul", "c:\nul", "c:\a\con.txt", "z:\nosuch\x", "q:\a")
    T "fso.GetAbsolutePathName(""" & k & """)"
Next
T "fso.GetFolder(""C:\Windows"").SubFolders(""system32"").Path"
T "fso.GetFolder(""C:\Windows"").Files(""EXPLORER.exe"").Path"
T "fso.GetFolder(""c:\windows"").Files(""EXPLORER.exe"").Name"
T "fso.GetSpecialFolder(2).Path = sh.ExpandEnvironmentStrings(""%TEMP%"")"
T "fso.GetSpecialFolder(1.5).Name"
T "TypeName(fso.GetSpecialFolder(0))"

Title "drives"
For Each k In Array("c", "C", "c:", "c:\", "C:\\", "c:/", "c:\windows", "cc", "1", "", " c", "q", "q:\", "\\srv", "\\srv\share", "\\localhost\c$", "\\localhost\c$\", "\\localhost\c$\windows")
    T "fso.DriveExists(""" & k & """)"
    T "fso.GetDrive(""" & k & """).Path"
    T "fso.GetDriveName(""" & k & """)"
Next
T "fso.GetDrive(""c"").DriveLetter & fso.GetDrive(""c"").RootFolder.Path & fso.GetDrive(""c"").RootFolder.Name"
T "fso.GetDrive(""c"")"
T "TypeName(fso.GetDrive(""c"")) & TypeName(fso.GetDrive(""c"").RootFolder) & TypeName(fso.GetDrive(""c"").TotalSize) & TypeName(fso.GetDrive(""c"").SerialNumber) & TypeName(fso.GetDrive(""c"").DriveType)"
T "fso.Drives(""c"").Path & fso.Drives.Item(""C:"").Path"
T "fso.Drives(1).Path"
T "fso.Drives(""q"").Path"

Title "files and folders"
tmp = fso.GetSpecialFolder(2).Path & "\Amber_Difftest11"
If fso.FolderExists(tmp) Then fso.DeleteFolder tmp, True
fso.CreateFolder tmp : fso.CreateFolder tmp & "\here"
sh.CurrentDirectory = tmp & "\here"
Sub Put(name, x)
    Dim t
    Set t = fso.CreateTextFile(tmp & "\" & name, True)
    t.Write x
    t.Close
End Sub
' What a few statements do to a small tree of files, and what is there afterwards.
Function Tree(p)
    Dim q, r
    r = ""
    For Each q In fso.GetFolder(p).Files
        r = r & q.Name & " "
    Next
    For Each q In fso.GetFolder(p).SubFolders
        r = r & q.Name & "(" & Tree(q.Path) & ") "
    Next
    Tree = Trim(r)
End Function
Sub F(code)
    Dim n
    x = Empty
    If fso.FolderExists(tmp & "\t") Then fso.DeleteFolder tmp & "\t", True
    fso.CreateFolder tmp & "\t" : fso.CreateFolder tmp & "\t\Sub" : fso.CreateFolder tmp & "\t\Sub\deep" : fso.CreateFolder tmp & "\t\other"
    Put "t\One.txt", "1" : Put "t\two.txt", "22" : Put "t\Sub\in.txt", "333" : Put "t\Sub\deep\x.dat", "4444"
    y = "" : w = tmp & "\t\"
    On Error Resume Next
    Err.Clear
    Execute code
    n = Err.Number
    On Error GoTo 0
    WScript.Echo code & "  ->  error " & n & " [" & Show(y) & "] " & Tree(tmp & "\t")
End Sub
For Each k In Array("w & ""Sub""", "w & ""Sub\""", "w & ""sub\\""", "w & ""S*""", "w & ""S*\""", "w & ""nosuch""", "w & ""nosuch\""", "w & ""no*""", "w & ""One.txt""", "w & ""*""")
    F "fso.DeleteFolder " & k
    F "fso.CopyFolder " & k & ", w & ""new"""
    F "fso.CopyFolder " & k & ", w & ""new\"""
    F "fso.CopyFolder " & k & ", w & ""other"""
    F "fso.CopyFolder " & k & ", w & ""other\"""
    F "fso.MoveFolder " & k & ", w & ""new"""
    F "fso.MoveFolder " & k & ", w & ""other"""
    F "fso.MoveFolder " & k & ", w & ""other\"""
Next
For Each k In Array("w & ""One.txt""", "w & ""one.TXT\""", "w & ""*.txt""", "w & ""?wo.*""", "w & ""nosuch.txt""", "w & ""n*.txt""", "w & ""Sub""", "w & ""*""")
    F "fso.DeleteFile " & k
    F "fso.CopyFile " & k & ", w & ""copy.txt"""
    F "fso.CopyFile " & k & ", w & ""other"""
    F "fso.CopyFile " & k & ", w & ""other\"""
    F "fso.CopyFile " & k & ", w & ""nosuch\"""
    F "fso.CopyFile " & k & ", w & ""two.txt"", False"
    F "fso.MoveFile " & k & ", w & ""moved.txt"""
    F "fso.MoveFile " & k & ", w & ""other"""
    F "fso.MoveFile " & k & ", w & ""other\"""
    F "fso.MoveFile " & k & ", w & ""two.txt"""
Next
F "fso.CopyFolder w & ""Sub"", w & ""Sub"""
F "fso.CopyFolder w & ""Sub"", w & ""Sub\deep"""
F "fso.CopyFolder w & ""Sub"", w & ""Sub\deep\"""
F "fso.MoveFolder w & ""Sub"", w & ""Sub\deep\"""
F "fso.MoveFolder w & ""Sub"", w & ""SUB"""
F "fso.MoveFile w & ""One.txt"", w & ""ONE.TXT"""
F "fso.CopyFile w & ""One.txt"", w & ""one.txt"""
F "fso.CopyFolder w & ""Sub"", w & ""a\b"""
F "fso.CopyFolder w & ""Sub"", w & ""One.txt"""
F "fso.CopyFolder w & ""Sub"", w & ""other"", False : fso.CopyFolder w & ""Sub"", w & ""other"", False"
F "fso.CreateFolder w & ""a\"""
F "fso.CreateFolder w & ""a\\"""
F "fso.CreateFolder w & ""a/b"""
F "fso.CreateFolder w & "" a """
F "fso.CreateFolder w & ""a."""
F "fso.CreateFolder w & ""Sub"""
F "fso.CreateFolder w & ""One.txt"""
F "y = fso.CreateFolder(w & ""AbC"").Path : y = Mid(y, Len(w))"
F "y = fso.CreateFolder(w & ""AbC"").Name & fso.GetFolder(w & ""abc"").Name"
F "fso.GetFolder(w & ""Sub"").Name = ""ren"" : y = fso.GetFolder(w & ""REN"").Name"
F "Set x = fso.GetFolder(w & ""Sub"") : x.Name = ""ren"" : y = Mid(x.Path, Len(w)) & x.Files.Count"
F "fso.GetFolder(w & ""Sub"").Name = ""other"""
F "fso.GetFolder(w & ""Sub"").Name = """""
F "fso.GetFolder(w & ""Sub"").Name = ""a\b"""
F "fso.GetFile(w & ""One.txt"").Name = ""two.txt"""
F "fso.GetFile(w & ""One.txt"").Name = ""a:b"""
F "Set x = fso.GetFile(w & ""One.txt"") : x.Move w & ""other\"" : y = Mid(x.Path, Len(w))"
F "Set x = fso.GetFile(w & ""One.txt"") : x.Move w & ""q.txt"" : y = Mid(x.Path, Len(w)) & x.Size"
F "Set x = fso.GetFile(w & ""One.txt"") : x.Copy w & ""q.txt"" : y = Mid(x.Path, Len(w))"
F "Set x = fso.GetFile(w & ""One.txt"") : x.Copy w & ""other"""
F "Set x = fso.GetFile(w & ""One.txt"") : x.Copy w & ""two.txt"", False"
F "Set x = fso.GetFile(w & ""One.txt"") : x.Delete : y = x.Name : y = y & x.Size"
F "Set x = fso.GetFolder(w & ""Sub"") : x.Delete"
F "Set x = fso.GetFolder(w & ""Sub"") : x.Move w & ""other\"" : y = Mid(x.Path, Len(w))"
F "Set x = fso.GetFolder(w & ""Sub"") : x.Move w & ""other"""
F "Set x = fso.GetFolder(w & ""Sub"") : x.Copy w & ""other"""
F "Set x = fso.GetFolder(w & ""Sub"") : x.Copy w & ""other\"""
F "Set x = fso.GetFolder(w & ""Sub"").Files : fso.DeleteFile w & ""Sub\in.txt"" : y = x.Count"
F "Set x = fso.GetFolder(w).SubFolders.Add(""Added"") : y = TypeName(x) & x.Name"
F "Set x = fso.GetFolder(w).SubFolders.Add(""Sub"")"
F "Set x = fso.GetFolder(w).CreateTextFile(""made.txt"") : x.Close"
F "Set x = fso.GetFolder(w).CreateTextFile(""One.txt"", False) : x.Close"
F "y = fso.GetFolder(w).Files(""ONE.txt"").Name"
F "y = fso.GetFolder(w).Files(""nosuch"").Name"
F "y = fso.GetFolder(w).Files("""").Name"
F "y = fso.GetFolder(w).Files(1).Name"
F "y = fso.GetFolder(w).Files(""*"").Name"
F "y = fso.GetFolder(w).SubFolders(""nosuch"").Name"
F "y = fso.GetFolder(w).SubFolders(1).Name"
F "y = fso.GetFolder(w).SubFolders("""").Name"
F "y = fso.GetFolder(w).SubFolders(""Sub\deep"").Name"
F "y = fso.GetFolder(w).Files(""Sub\in.txt"").Name"
F "y = fso.GetFolder(w).Files.Item(""One.txt"")"
F "fso.GetFile(w & ""One.txt"").Attributes = 1 : fso.DeleteFile w & ""One.txt"""
F "fso.GetFile(w & ""One.txt"").Attributes = 1 : fso.DeleteFile w & ""*.txt"""
F "fso.GetFile(w & ""One.txt"").Attributes = 1 : fso.DeleteFile w & ""One.txt"", True"
F "fso.GetFile(w & ""One.txt"").Attributes = 1 : fso.CopyFile w & ""two.txt"", w & ""One.txt"""
F "fso.GetFile(w & ""One.txt"").Attributes = 1 : fso.MoveFile w & ""One.txt"", w & ""q.txt"" : y = fso.GetFile(w & ""q.txt"").Attributes : fso.GetFile(w & ""q.txt"").Attributes = 0"
F "fso.GetFile(w & ""One.txt"").Attributes = 1 : Set x = fso.CreateTextFile(w & ""One.txt"", True)"
F "fso.GetFile(w & ""Sub\in.txt"").Attributes = 1 : fso.DeleteFolder w & ""Sub"""
F "fso.GetFile(w & ""Sub\in.txt"").Attributes = 1 : fso.DeleteFolder w & ""Sub"", True"
F "fso.GetFolder(w & ""Sub"").Attributes = 1 : fso.DeleteFolder w & ""Sub"""
F "fso.GetFile(w & ""One.txt"").Attributes = 2 : y = Tree(w) & fso.GetFolder(w).Files.Count"
F "fso.GetFile(w & ""One.txt"").Attributes = 16"
F "fso.GetFile(w & ""One.txt"").Attributes = 64"
F "fso.GetFile(w & ""One.txt"").Attributes = 128 : y = fso.GetFile(w & ""One.txt"").Attributes"
F "y = fso.GetFolder(w).Attributes & fso.GetFile(w & ""One.txt"").Attributes & fso.GetFolder(""C:\"").Attributes"
F "y = fso.GetFolder(w).Size & fso.GetFolder(w).Type & fso.GetFile(w & ""Sub\deep\x.dat"").Type & fso.GetFile(w & ""One.txt"").Type"
F "y = fso.FileExists(w & ""One.txt"") & fso.FileExists(w & ""One.txt\"") & fso.FileExists(w & ""Sub"") & fso.FileExists(w & ""*.txt"") & fso.FileExists("" "") & fso.FileExists(w & ""one.txt "") & fso.FileExists(w & ""One.txt."")"
F "y = fso.FolderExists(w) & fso.FolderExists(w & ""\"") & fso.FolderExists(w & ""One.txt"") & fso.FolderExists(w & ""S*"") & fso.FolderExists(w & ""Sub"") & fso.FolderExists(w & ""Sub/deep"") & fso.FolderExists(w & ""Sub."")"
F "y = fso.GetFileVersion(w & ""One.txt"") & ""|"""
F "y = fso.GetFileVersion(w & ""nosuch"") & ""|"""
F "fso.DeleteFile w & ""One.txt"" : fso.DeleteFile w & ""One.txt"""
F "fso.MoveFolder w & ""Sub"", w & ""Sub"""
F "fso.MoveFolder w & ""Sub"", w & ""Sub\deep\new"""
F "fso.MoveFolder w & ""Sub"", w & ""Sub\new"""
F "fso.MoveFolder w & ""Sub"", w & ""nosuch\new"""
F "fso.MoveFolder w & ""Sub"", w & ""nosuch\"""
F "fso.MoveFolder w & ""Sub"", w & ""One.txt"""
F "fso.MoveFolder w & ""One.txt"", w & ""q"""
F "fso.MoveFile w & ""One.txt"", w & ""One.txt"""
F "fso.MoveFile w & ""One.txt"", w & ""nosuch\q.txt"""
F "fso.MoveFile w & ""*.txt"", w & ""q"""
F "fso.MoveFile w & ""*.txt"", w & ""nosuch\"""
F "fso.CopyFile w & ""One.txt"", w & ""One.txt"", False"
F "fso.CopyFile w & ""*.txt"", w & ""One.txt"""
F "fso.CopyFile w & ""One.txt"", w & ""nosuch\q.txt"""
F "fso.CopyFile w & ""One.txt"", """""
F "fso.CopyFile """", w & ""q"""
F "fso.CopyFile w & ""S*\in.txt"", w & ""q.txt"""
F "fso.CopyFile w & ""Sub\i*.txt"", w"
F "fso.CopyFile w & ""Sub\in.txt"", w"
F "fso.CopyFile w & ""One.txt"", w & ""q*.txt"""
F "fso.CopyFile w & ""One.txt"", w & ""a:b"""
F "fso.CopyFile w & ""One.txt"", w & ""a<b"""
F "fso.CopyFolder w & ""S*\deep"", w & ""q"""
F "fso.CopyFolder w & ""Sub\d*"", w & ""other"""
F "fso.CopyFolder w & ""Sub"", w & ""nosuch\q"""
F "fso.CopyFolder w & ""Sub"", w & ""nosuch\"""
F "fso.CopyFolder w & ""Sub"", w & ""q*"""
F "fso.CopyFolder w & ""Sub"", w & ""q<"""
F "fso.CopyFolder """", w & ""q"""
F "fso.DeleteFile """""
F "fso.DeleteFile w"
F "fso.DeleteFile w & ""Sub\"""
F "fso.DeleteFile w & ""S*\in.txt"""
F "fso.DeleteFile w & ""Sub\*"""
F "fso.DeleteFile w & ""a<b"""
F "fso.DeleteFile w & ""One.txt."""
F "fso.DeleteFolder w & ""S*\deep"""
F "fso.DeleteFolder w & ""Sub\deep"""
F "fso.DeleteFolder w & ""Sub."""
F "fso.CreateFolder w & ""a*"""
F "fso.CreateFolder w & ""a<b"""
F "fso.CreateFolder w & ""a:b"""
F "fso.CreateFolder w & ""nosuch\a"""
F "fso.CreateFolder w & ""Sub\deep\..\..\up"""
F "fso.CreateFolder """""
F "fso.CreateTextFile(w & ""a*"").Close"
F "fso.CreateTextFile(w & ""Sub"").Close"
F "fso.CreateTextFile(w & ""Sub\"").Close"
F "fso.CreateTextFile(w & ""nosuch\a"").Close"
F "fso.CreateTextFile("""").Close"
F "fso.CreateTextFile(w & ""a."").Close"
F "fso.CreateTextFile(w & ""a "").Close"
F "fso.OpenTextFile(w & ""Sub"").Close"
F "fso.OpenTextFile(w & ""nosuch\a"").Close"
F "fso.OpenTextFile(w & ""nosuch\a"", 2, True).Close"
F "fso.OpenTextFile(w & ""a*"").Close"
F "fso.OpenTextFile("""").Close"
F "fso.OpenTextFile(w & ""q"", 2).Close"
F "fso.OpenTextFile(w & ""q"", 8).Close"
F "fso.OpenTextFile(w & ""q"", 8, True).Close"
F "fso.OpenTextFile(w & ""One.txt"", 2).Close : y = fso.GetFile(w & ""One.txt"").Size"
F "fso.OpenTextFile(w & ""One.txt"", 3).Close"
F "y = fso.GetFile(w).Name"
F "y = fso.GetFile(w & ""Sub"").Name"
F "y = fso.GetFile("""").Name"
F "y = fso.GetFile(w & ""*.txt"").Name"
F "y = fso.GetFile(w & ""nosuch\a"").Name"
F "y = fso.GetFile(w & ""One.txt\"").Name"
F "y = fso.GetFile(w & ""One.txt."").Name"
F "y = fso.GetFolder(w & ""One.txt"").Name"
F "y = fso.GetFolder(w & ""S*"").Name"
F "y = fso.GetFolder("""").Name"
F "y = fso.GetFolder(w & ""Sub."").Name"
F "y = fso.GetFolder(w & ""Sub/deep/"").Name"
F "y = fso.GetFolder(w & ""Sub\deep\.."").Name"
For Each k In Array("a*b", "a/b", "a<b", "", " ", ".", "..", "nul", "a.", "a ", "ONE.txt", "Two.TXT", "new")
    If LCase(k) <> "one.txt" Then F "Set x = fso.GetFile(w & ""One.txt"") : x.Name = """ & k & """ : y = x.Name"
    F "Set x = fso.GetFolder(w & ""Sub"") : x.Name = """ & k & """ : y = x.Name"
Next

Title "a file or folder that is gone"
For Each k In Array("Name", "Path", "ShortName", "ShortPath", "Size", "Type", "Attributes", "DateCreated", "DateLastModified", "DateLastAccessed", "Drive.Path", "ParentFolder.Name", "OpenAsTextStream.ReadAll", "Delete", "Copy(w & ""q"")", "Move(w & ""q"")")
    F "Set x = fso.GetFile(w & ""One.txt"") : fso.DeleteFile w & ""One.txt"" : y = TypeName(x." & k & ")"
    F "Set x = fso.GetFile(w & ""One.txt"") : x.Delete : y = TypeName(x." & k & ")"
    F "Set x = fso.GetFile(w & ""One.txt"") : fso.MoveFile w & ""One.txt"", w & ""q.txt"" : y = TypeName(x." & k & ")"
Next
For Each k In Array("Name", "Path", "ShortName", "ShortPath", "Size", "Type", "Attributes", "DateCreated", "IsRootFolder", "Drive.Path", "ParentFolder.Name", "Files.Count", "SubFolders.Count", "Files", "Delete", "Copy(w & ""q"")", "Move(w & ""q"")", "CreateTextFile(""a"")")
    F "Set x = fso.GetFolder(w & ""Sub"") : fso.DeleteFolder w & ""Sub"" : y = TypeName(x." & k & ")"
    F "Set x = fso.GetFolder(w & ""Sub"") : x.Delete : y = TypeName(x." & k & ")"
    F "Set x = fso.GetFolder(w & ""Sub"") : fso.MoveFolder w & ""Sub"", w & ""q"" : y = TypeName(x." & k & ")"
Next
F "Set x = fso.GetFile(w & ""One.txt"") : x.Delete : Put ""t\One.txt"", ""again"" : y = x.Name & x.Size"
F "Set x = fso.GetFile(w & ""One.txt"") : Put ""t\One.txt"", ""longer"" : y = x.Size"
F "Set x = fso.GetFolder(w) : y = x.Files.Count : Put ""t\more.txt"", ""1"" : y = y & x.Files.Count"
F "Set x = fso.GetFolder(w).Files : y = x.Count : Put ""t\more.txt"", ""1"" : y = y & x.Count"
Sub Meanwhile(n)
    If n = "One.txt" Then fso.DeleteFile w & "two.txt" : Put "t\zz.txt", "1"
End Sub
Sub Meantime(n)
    If n = "other" Then fso.DeleteFolder w & "Sub"
End Sub
F "y = """" : For Each x In fso.GetFolder(w).Files : y = y & x.Name & "" "" : Meanwhile x.Name : Next"
F "y = """" : For Each x In fso.GetFolder(w).SubFolders : y = y & x.Name & "" "" : Meantime x.Name : Next"
F "y = """" : For Each x In fso.GetFolder(w).Files : y = y & x.Name & "" "" : x.Delete : Next"
F "y = """" : For Each x In fso.GetFolder(w).Files : y = y & x.Name & "" "" : x.Name = ""r"" & x.Name : Next"

Title "full paths"
For Each k In Array("c:\progra~1", "C:\PROGRA~1\nosuch\x", "c:\progra~1\COMMON~1", "c:\win*", "c:\windows\sys*32", "c:\windows\nosuch\SYSTEM32", "c:\nosuch\..\windows", "c:\windows \system32", "c:\windows.\system32", "c:\windows\system32.", "c:\windows\system32\.", "c:\users\public\DOCUMENTS\x.TXT", "\windows\system32", "/windows", "c:", "C:", "c:.", "c:\\windows\\system32", "\\?\c:\windows\SYSTEM32", "\\.\c:\windows", "c:\windows\system32:x", "file:///c:/windows")
    T "fso.GetAbsolutePathName(""" & k & """)"
    T "fso.GetFileName(""" & k & """) & ""|"" & fso.GetParentFolderName(""" & k & """) & ""|"" & fso.GetBaseName(""" & k & """) & ""|"" & fso.GetExtensionName(""" & k & """) & ""|"" & fso.GetDriveName(""" & k & """)"
Next
OnPurpose "r = fso.GetAbsolutePathName(""c:\WINDOWS\*"")"

Title "streams"
Put "a.txt", "one" & vbCrLf & "two" & vbCrLf & "three"
' What a reader sees of what is written meanwhile. Set a = the reader, b = the writer.
Sub R(what, code)
    Dim n
    y = "" : a = Empty : b = Empty : grow = tmp & "\grow.txt"
    Put "grow.txt", "one" & vbCrLf & "two" & vbCrLf
    On Error Resume Next
    Err.Clear
    Execute code
    n = Err.Number
    Err.Clear
    a.Close
    b.Close
    Err.Clear
    On Error GoTo 0
    WScript.Echo what & "  ->  error " & n & " [" & Show(y) & "]"
End Sub
Sub Add(x)
    Dim t
    Set t = fso.OpenTextFile(grow, 8)
    t.Write x
    t.Close
End Sub
R "opened, then added to, then read", "Set a = fso.OpenTextFile(grow) : Add ""three"" : y = a.ReadAll"
R "opened, one asked for the end, added to, read", "Set a = fso.OpenTextFile(grow) : y = a.AtEndOfStream : Add ""three"" : y = y & a.ReadAll"
R "opened, a line, added to, all lines", "Set a = fso.OpenTextFile(grow) : y = a.ReadLine : Add ""three"" : Do Until a.AtEndOfStream : y = y & ""["" & a.ReadLine & ""]"" : Loop"
R "opened, a line, added to, the rest, again", "Set a = fso.OpenTextFile(grow) : y = a.ReadLine : Add ""three"" : y = y & ""["" & a.ReadAll & ""]"" & a.AtEndOfStream : y = y & a.ReadAll"
R "at the end, half a line added, the other half", "Set a = fso.OpenTextFile(grow) : a.ReadAll : Add ""thr"" : y = a.ReadLine : Add ""ee"" & vbCrLf : y = y & ""["" & a.ReadLine & ""]"" & a.Line & a.AtEndOfStream"
R "at the end, half a line added, not read, the other half", "Set a = fso.OpenTextFile(grow) : a.ReadAll : Add ""thr"" : y = a.AtEndOfStream : Add ""ee"" & vbCrLf : y = y & ""["" & a.ReadLine & ""]"" & a.Line & a.AtEndOfStream"
R "at the end, added three times", "Set a = fso.OpenTextFile(grow) : a.ReadAll : For i = 1 To 3 : Add ""x"" & i & vbCrLf : Do Until a.AtEndOfStream : y = y & a.ReadLine & "","" : Loop : Next : y = y & a.Line"
R "at the end, a lot added", "Set a = fso.OpenTextFile(grow) : a.ReadAll : Add String(100000, ""x"") : y = Len(a.ReadAll) & a.AtEndOfStream"
R "a long file, a line, added to, the rest", "Add String(100000, ""x"") & vbCrLf : Set a = fso.OpenTextFile(grow) : y = a.ReadLine : Add ""three"" : y = y & Len(a.ReadAll) & a.AtEndOfStream"
R "at the end, Read and Skip", "Set a = fso.OpenTextFile(grow) : a.Skip 8 : y = a.Read(5) : Add ""abc"" : y = y & a.Read(2) : a.Skip 1 : y = y & a.AtEndOfStream & a.Column"
R "at the end, ReadAll without anything new", "Set a = fso.OpenTextFile(grow) : y = a.ReadAll : y = y & a.ReadAll"
R "at the end, ReadLine without anything new", "Set a = fso.OpenTextFile(grow) : y = a.ReadAll : y = y & a.ReadLine"
R "at the end, Read(0), Skip 0", "Set a = fso.OpenTextFile(grow) : y = a.ReadAll : y = a.Read(0) : a.Skip 0 : y = y & ""ok"""
R "at the end, SkipLine", "Set a = fso.OpenTextFile(grow) : y = a.ReadAll : a.SkipLine"
R "made smaller while it is read", "Set a = fso.OpenTextFile(grow) : y = a.ReadLine : Set b = fso.CreateTextFile(grow, True) : b.Write ""z"" : b.Close : y = y & a.ReadAll & a.AtEndOfStream"
R "deleted while it is read", "Set a = fso.OpenTextFile(grow) : fso.DeleteFile grow"
R "deleted after Close", "Set a = fso.OpenTextFile(grow) : a.Close : fso.DeleteFile grow : y = fso.FileExists(grow)"
R "deleted after Set Nothing", "Set a = fso.OpenTextFile(grow) : Set a = Nothing : fso.DeleteFile grow : y = fso.FileExists(grow)"
R "deleted after ReadAll on a temporary object", "y = fso.OpenTextFile(grow).ReadAll : fso.DeleteFile grow : y = y & fso.FileExists(grow)"
R "used after Close", "Set a = fso.OpenTextFile(grow) : a.Close : y = a.AtEndOfStream"
R "closed twice", "Set a = fso.OpenTextFile(grow) : a.Close : a.Close : y = TypeName(a)"
R "Line after Close", "Set a = fso.OpenTextFile(grow) : a.ReadLine : a.Close : y = a.Line"
R "writer: Line, Column", "Set a = fso.CreateTextFile(grow, True) : a.Write ""ab"" & vbCrLf & ""c"" : y = a.Line & a.Column : a.Write vbCr : y = y & a.Line & a.Column : a.Write vbLf : y = y & a.Line & a.Column"
R "writer: AtEndOfStream", "Set a = fso.CreateTextFile(grow, True) : y = a.AtEndOfStream"
R "writer: AtEndOfLine", "Set a = fso.CreateTextFile(grow, True) : y = a.AtEndOfLine"
R "append: Line, Column", "Set a = fso.OpenTextFile(grow, 8) : y = a.Line & a.Column : a.Write ""x"" : y = y & a.Line & a.Column"
R "append: Line in a file without a last line end", "Add ""abc"" : Set a = fso.OpenTextFile(grow, 8) : y = a.Line & a.Column"
For Each k In Array("a" & vbCr & "b", "a" & vbLf & "b", "a" & vbCrLf, vbCrLf & vbCrLf, vbCr & vbCr & vbLf, "a" & Chr(0) & "b", "a" & Chr(26) & "b", "", vbLf & vbCr, "a" & vbFormFeed & "b" & vbVerticalTab & "c")
    Put "b.txt", k
    y = "" : Set a = fso.OpenTextFile(tmp & "\b.txt")
    Do Until a.AtEndOfStream
        y = y & a.Line & "," & a.Column & a.AtEndOfLine & a.Read(1)
    Loop
    y = y & a.Line & "," & a.Column & a.AtEndOfLine : a.Close
    Set a = fso.OpenTextFile(tmp & "\b.txt") : y = y & " lines "
    Do Until a.AtEndOfStream
        y = y & "[" & a.ReadLine & "]" & a.Line & "," & a.Column
    Loop
    a.Close
    WScript.Echo "text " & Show(k) & ": " & Show(y)
Next
For Each k In Array("Null", "Empty", "True", "5", "1.5", "Nothing", "Array(1)", "#1/2/2020#", "CCur(1.5)", "fso.GetFolder(""C:\"")", "d")
    S "Dim q : Set q = fso.CreateTextFile(tmp & ""\c.txt"", True) : q.Write " & k & " : q.Close : r = fso.OpenTextFile(tmp & ""\c.txt"").ReadAll"
    S "Dim q : Set q = fso.CreateTextFile(tmp & ""\c.txt"", True) : q.WriteLine " & k & " : q.Close : r = fso.OpenTextFile(tmp & ""\c.txt"").ReadAll"
    If k <> "Null" Then S "WScript.StdOut.Write """" : WScript.StdOut.WriteLine " & k & " : r = ""written"""
Next
OnPurpose "WScript.StdOut.Write Null : r = ""written"""
S "WScript.StdOut.WriteLine"
S "WScript.StdOut.Write"
S "WScript.StdOut.WriteBlankLines 1"
S "WScript.StdOut.WriteBlankLines -1"
S "r = WScript.StdOut.ReadLine"
S "r = WScript.StdOut.Line & WScript.StdOut.Column"
S "r = WScript.StdOut.AtEndOfStream"
S "Dim q : Set q = fso.CreateTextFile(tmp & ""\u.txt"", True, True) : q.WriteLine ""a"" & ChrW(8364) : q.Close : r = fso.GetFile(tmp & ""\u.txt"").Size & fso.OpenTextFile(tmp & ""\u.txt"", 1, False, -1).ReadAll"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\u.txt"", 8, False, -1) : q.Write ""b"" : q.Close : r = fso.GetFile(tmp & ""\u.txt"").Size & fso.OpenTextFile(tmp & ""\u.txt"", 1, False, -2).ReadAll"
S "r = fso.OpenTextFile(tmp & ""\u.txt"", 1, False, -1).Read(1)"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\u2.txt"", 8, True, -1) : q.Write ""b"" : q.Close : r = fso.GetFile(tmp & ""\u2.txt"").Size"
S "Dim q : Set q = fso.CreateTextFile(tmp & ""\u3.txt"", True, True) : q.Close : r = fso.GetFile(tmp & ""\u3.txt"").Size"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\u3.txt"", 1, False, -1) : r = q.AtEndOfStream : q.ReadAll"
S "fso.OpenTextFile tmp & ""\nosuch.txt"", 1, True : r = fso.FileExists(tmp & ""\nosuch.txt"")"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\a.txt"", 1, False, 5)"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\a.txt"", 0)"
S "r = fso.GetFile(tmp & ""\a.txt"").OpenAsTextStream.ReadLine"
S "r = fso.GetFile(tmp & ""\a.txt"").OpenAsTextStream(1, 0).ReadLine"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\a.txt"") : r = q.Read(100) & q.AtEndOfStream"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\a.txt"") : q.Skip 100 : r = q.AtEndOfStream & q.Line & q.Column"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\a.txt"") : r = q.Read(1.5)"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\a.txt"") : r = q.Read(""2"")"

Title "registry"
Const KEY = "HKCU\Software\AmberDiffTest11\"
For Each k In Array("5", "CByte(5)", "CLng(5)", "258", "70000", "-1", "CLng(-1)", "2147483647", "2147483648.0", "4294967295.0", "4294967296.0", "1.5", "2.5", "CCur(2.5)", "True", """7""", """x""", """""", "Null", "Empty", "Array(1, 2)", "Array(""a"", ""b"")", "#1/2/2020#", "Nothing", "ChrW(233) & ""%x%""")
    For Each x In Array("", "REG_SZ", "REG_EXPAND_SZ", "REG_DWORD", "REG_BINARY", "REG_MULTI_SZ", "REG_NONE")
        If x = "" Then y = "" Else y = ", """ & x & """"
        ' Amber also writes arrays as REG_BINARY and REG_MULTI_SZ
        If Left(k, 5) <> "Array" Or (x <> "REG_BINARY" And x <> "REG_MULTI_SZ") Then S "sh.RegWrite KEY & ""v"", " & k & y & " : r = sh.RegRead(KEY & ""v"")"
    Next
Next
S "sh.RegWrite KEY & ""sub\"", ""default"" : r = sh.RegRead(KEY & ""sub\"")"
S "r = sh.RegRead(KEY & ""sub"")"
S "r = sh.RegRead(KEY)"
S "sh.RegWrite KEY & ""sub2\"", """" : r = sh.RegRead(KEY & ""sub2\"")"
S "sh.RegWrite KEY & ""a\b\c\v"", 1 : r = sh.RegRead(KEY & ""a\b\c\v"")"
S "sh.RegDelete KEY & ""a\"""
S "sh.RegDelete KEY & ""a\b\c\"" : r = 1"
S "r = sh.RegRead(KEY & ""a\b\c\v"")"
S "sh.RegDelete KEY & ""nosuch"""
S "sh.RegDelete KEY & ""nosuch\"""
S "r = sh.RegRead(""HKEY_CURRENT_USER\Software\AmberDiffTest11\v"") = sh.RegRead(KEY & ""v"")"
S "r = sh.RegRead(""HKCU\software\amberdifftest11\V"") = sh.RegRead(KEY & ""v"")"
S "r = sh.RegRead(""HKCU/Software/AmberDiffTest11/v"")"
S "r = sh.Run(""reg add HKCU\Software\AmberDiffTest11 /v m /t REG_MULTI_SZ /d one\0two /f"", 0, True) : r = sh.RegRead(KEY & ""m"")"
S "r = sh.Run(""reg add HKCU\Software\AmberDiffTest11 /v e /t REG_BINARY /f"", 0, True) : r = sh.RegRead(KEY & ""e"")"
S "r = sh.Run(""reg add HKCU\Software\AmberDiffTest11 /v dw /t REG_DWORD /d 4294967295 /f"", 0, True) : r = sh.RegRead(KEY & ""dw"")"
For Each x In Array("a\b\c\", "a\b\", "a\", "sub\", "sub2\", "")
    S "sh.RegDelete KEY & """ & x & """"
Next
S "r = sh.RegRead(KEY)"

Title "shell"
S "r = sh.ExpandEnvironmentStrings(""%windir%%WINDIR%%%windir%%"")"
S "r = sh.ExpandEnvironmentStrings(""100% %nosuch% %"")"
S "r = sh.ExpandEnvironmentStrings("""")"
S "r = sh.Environment(""Process"")(""windir"") & sh.Environment(""PROCESS"").Item(""WinDir"")"
S "sh.Environment(""Process"")(""AMBER_X"") = 5 : r = sh.Environment(""Process"")(""AMBER_X"")"
S "sh.Environment(""Process"")(""AMBER_X"") = """" : r = sh.Environment(""Process"")(""AMBER_X"") & sh.ExpandEnvironmentStrings(""[%AMBER_X%]"")"
S "sh.Environment(""Process"").Remove ""AMBER_NOSUCH"" : r = 1"
S "r = TypeName(sh.Environment(""Process"").Count) & TypeName(sh.Environment(""Process"").Length)"
S "r = sh.Run(""cmd /c exit 300"", 0, True)"
S "r = sh.Run(""cmd /c exit -1"", 0, True)"
S "r = sh.Run(""%ComSpec% /c exit 4"", 0, True)"
S "r = sh.Run(""cmd /c exit 5"", 0, 1)"
S "r = sh.Run(""cmd /c exit 5"", ""0"", ""True"")"
S "r = sh.Run(""cmd /c exit 5"", Null, True)"
S "Dim q : Set q = sh.Exec(""cmd /c exit 9"") : Do While q.Status = 0 : WScript.Sleep 20 : Loop : r = q.ExitCode & q.Status & TypeName(q.ProcessID)"
S "Dim q : Set q = sh.Exec(""cmd /c echo a& echo b"") : r = """" : Do Until q.StdOut.AtEndOfStream : r = r & ""["" & q.StdOut.ReadLine & ""]"" : Loop : r = r & q.StdOut.Line"
S "Dim q : Set q = sh.Exec(""cmd /c echo a"") : r = q.StdOut.Read(1) & q.StdOut.ReadAll & q.StdOut.AtEndOfStream"
S "Dim q : Set q = sh.Exec(""cmd /c more"") : q.StdIn.Close : q.StdIn.Write ""a"""
S "Dim q : Set q = sh.Exec(""sort"") : q.StdIn.WriteLine ""b"" : q.StdIn.WriteLine ""a"" : q.StdIn.Close : r = q.StdOut.ReadAll"
S "Dim q : Set q = sh.Exec(""cmd /c exit"") : WScript.Sleep 300 : r = q.StdOut.ReadAll"
S "Dim q : Set q = sh.Exec(""cmd /c exit"") : WScript.Sleep 300 : r = q.StdOut.AtEndOfStream & q.StdErr.AtEndOfStream"
S "Dim q : Set q = sh.Exec(""cmd"") : q.Terminate : WScript.Sleep 300 : r = q.Status & q.ExitCode"
S "Dim q : Set q = sh.Exec(""cmd /c echo a"") : r = q.StdOut.ReadAll : r = r & ""["" & q.StdOut.ReadAll & ""]"""
S "Dim q : Set q = sh.Exec(""cmd /c exit"") : r = q.StdOut.ReadAll : r = r & ""["" & q.StdOut.ReadAll & ""]"""
S "Dim q : Set q = sh.Exec(""cmd /c exit"") : r = q.StdOut.AtEndOfStream : r = r & ""["" & q.StdOut.ReadAll & ""]"""
S "Dim q : Set q = sh.Exec(""cmd /c exit"") : r = q.StdOut.ReadLine"
S "Dim q : Set q = sh.Exec(""cmd /c exit"") : r = q.StdOut.Read(1)"
S "Dim q : Set q = sh.Exec(""cmd /c exit"") : r = q.StdOut.AtEndOfLine & q.StdOut.Line & q.StdOut.Column"
S "Dim q : Set q = sh.Exec(""cmd /c exit"") : q.StdOut.SkipLine"
S "Dim q : Set q = sh.Exec(""cmd /c exit"") : q.StdOut.Skip 1"
S "Dim q : Set q = sh.Exec(""cmd /c echo a"") : r = q.StdOut.ReadLine : r = r & q.StdOut.AtEndOfStream & q.StdOut.ReadLine"
S "Dim q : Set q = sh.Exec(""cmd /c echo a"") : r = q.StdOut.ReadLine & q.StdOut.ReadLine"
S "Dim q : Set q = sh.Exec(""cmd /c echo a"") : r = q.StdOut.Read(100) & q.StdOut.AtEndOfStream"
S "Dim q : Set q = sh.Exec(""cmd /c <nul set /p x=no end of line"") : r = q.StdOut.ReadLine & q.StdOut.AtEndOfStream"
S "Dim q : Set q = sh.Exec(""cmd /c echo a"") : q.StdOut.Close : r = q.StdOut.ReadAll"
S "Dim q : Set q = sh.Exec(""cmd /c echo a"") : q.StdOut.Write ""x"""
S "Dim q : Set q = sh.Exec(""cmd /c more"") : r = q.StdIn.ReadAll"
S "Dim q : Set q = sh.Exec(""cmd /c more"") : q.StdIn.Write ""a"" & vbCrLf & ""b"" : r = q.StdIn.Line & "","" & q.StdIn.Column : q.StdIn.Close : r = r & q.StdOut.ReadAll"
S "Dim q : Set q = sh.Exec(""cmd /c exit"") : Do While q.Status = 0 : WScript.Sleep 10 : Loop : q.StdIn.Write ""a"""
S "Dim q : Set q = sh.Exec(""cmd /c echo a"") : r = TypeName(q) & TypeName(q.StdOut) & TypeName(q.StdIn) & q.Status"
S "sh.CurrentDirectory = tmp : r = (LCase(sh.CurrentDirectory) = LCase(tmp)) & fso.FileExists(""a.txt"") & (LCase(fso.GetAbsolutePathName(""a.txt"")) = LCase(tmp & ""\a.txt""))"
S "sh.CurrentDirectory = ""c:\windows"" : r = sh.CurrentDirectory"
S "sh.CurrentDirectory = ""C:\WINDOWS\"" : r = sh.CurrentDirectory"
S "sh.CurrentDirectory = ""c:"" : r = sh.CurrentDirectory"
S "sh.CurrentDirectory = ""c:\"" : r = sh.CurrentDirectory"
S "sh.CurrentDirectory = fso.GetFolder(""C:\Windows"") : r = sh.CurrentDirectory"
S "sh.CurrentDirectory = """""
S "Dim q : Set q = sh.CreateShortcut(tmp & ""\s.lnk"") : q.TargetPath = ""%windir%\notepad.exe"" : q.Arguments = ""a b"" : q.WindowStyle = 3 : q.Description = ""d"" : q.WorkingDirectory = tmp : q.IconLocation = ""x.ico, 2"" : q.HotKey = ""Alt+Ctrl+Z"" : q.Save : r = TypeName(q)"
S "Dim q : Set q = sh.CreateShortcut(tmp & ""\s.lnk"") : r = q.TargetPath & ""|"" & q.Arguments & ""|"" & q.WindowStyle & ""|"" & q.Description & ""|"" & (q.WorkingDirectory = tmp) & ""|"" & q.IconLocation & ""|"" & q.HotKey & ""|"" & fso.GetFileName(q.FullName)"
S "Dim q : Set q = sh.CreateShortcut(tmp & ""\new.lnk"") : r = q.TargetPath & ""|"" & q.Arguments & ""|"" & q.WindowStyle & ""|"" & q.IconLocation & ""|"" & q.HotKey"
S "Dim q : Set q = sh.CreateShortcut(tmp & ""\w.url"") : q.TargetPath = ""http://example.com/?a=b&c"" : q.Save : r = TypeName(q) & sh.CreateShortcut(tmp & ""\w.url"").TargetPath"
S "Dim q : Set q = sh.CreateShortcut(tmp & ""\no\s.lnk"") : q.TargetPath = ""c:\"" : q.Save"
S "Dim q : Set q = sh.CreateShortcut(tmp & ""\s.lnk"") : q.HotKey = ""nonsense"""
S "Dim q : Set q = sh.CreateShortcut(tmp & ""\s.lnk"") : q.WindowStyle = 99 : r = q.WindowStyle"
S "Dim q : Set q = sh.CreateShortcut(tmp & ""\s.lnk"") : r = q"
S "r = sh.SpecialFolders(0) & ""|"" & sh.SpecialFolders(17)"
S "r = sh.SpecialFolders(18)"
S "r = sh.SpecialFolders(""DESKTOP"") = sh.SpecialFolders.Item(""desktop"")"
S "r = sh.AppActivate(""no window has this title 8472"")"
sh.CurrentDirectory = fso.GetSpecialFolder(0).Path

Title "TypeName of COM objects"
For Each k In Array("Scripting.Dictionary", "Scripting.FileSystemObject", "WScript" & ".Shell", "WScript" & ".Network", "VBScript.RegExp", "ADODB.Connection", "ADODB.Command", "ADODB.Recordset", "ADODB.Stream", "ADODB.Record", "MSXML2.DOMDocument", "MSXML2.DOMDocument.6.0", "MSXML2.FreeThreadedDOMDocument.6.0", "MSXML2.XMLHTTP", "MSXML2.XMLHTTP.6.0", "MSXML2.ServerXMLHTTP.6.0", "Microsoft.XMLHTTP", "WinHttp.WinHttpRequest.5.1", "Shell.Application", "WbemScripting.SWbemLocator", "WbemScripting.SWbemDateTime", "htmlfile", "SAPI.SpVoice", "Schedule.Service", "HNetCfg.FwPolicy2", "Microsoft.Update.Session", "WindowsInstaller.Installer", "CDO.Message", "Scriptlet.TypeLib", "System.Collections.ArrayList", "ADSystemInfo", "WMPlayer.OCX", "WIA.CommonDialog", "WIA.ImageFile", "DAO.DBEngine.120", "Microsoft.Jet.OLEDB.4.0", "UPnP.UPnPDeviceFinder", "MSScriptControl.ScriptControl")
    S "Dim q : Set q = CreateObject(""" & k & """) : r = TypeName(q)"
Next
S "r = TypeName(GetObject(""winmgmts:\\.\root\cimv2""))"
S "r = TypeName(CreateObject(""Shell.Application"").NameSpace(0)) & TypeName(CreateObject(""Shell.Application"").NameSpace(0).Items) & TypeName(CreateObject(""Shell.Application"").Windows)"
S "Dim q : Set q = CreateObject(""MSXML2.DOMDocument.6.0"") : q.loadXML ""<a b='1'>t<!--c--></a>"" : r = TypeName(q.documentElement) & TypeName(q.documentElement.childNodes) & TypeName(q.documentElement.firstChild) & TypeName(q.documentElement.attributes) & TypeName(q.parseError) & TypeName(q.documentElement.selectNodes(""x""))"
S "Dim q : Set q = CreateObject(""ADODB.Recordset"") : r = TypeName(q.Fields) & TypeName(CreateObject(""ADODB.Connection"").Errors)"
S "r = TypeName(WScript.StdIn) & TypeName(WScript.Arguments)"
S "r = VarType(sh) & VarType(fso) & VarType(d)"
S "r = sh"
S "r = fso"
S "r = d"

Title "too many or too few arguments"
Dim ma, fi, fo, ou
re.Pattern = "(a)(b)" : Set ma = re.Execute("abab")
Put "a.txt", "one" & vbCrLf & "two"
Set fi = fso.GetFile(tmp & "\a.txt") : Set fo = fso.GetFolder(tmp) : Set ou = WScript.StdOut
d.RemoveAll : d.Add "k", "v"
For Each k In Array("fso.FileExists(""a"", ""b"")", "fso.GetFolder(""a"", 1)", "fso.GetTempName(1)", "fso.BuildPath(""a"")", "fso.BuildPath(""a"", ""b"", ""c"")", "fso.GetBaseName()", "fso.CreateTextFile(""a"", True, True, 1)", "fso.OpenTextFile()", "fso.OpenTextFile(""a"", 1, False, 0, 5)", "fso.GetSpecialFolder()", "fso.GetSpecialFolder(0, 1)", "fso.CopyFile(""a"")", "fso.CopyFile(""a"", ""b"", True, 1)", "fso.DeleteFile()", "fso.GetStandardStream()", "fso.Drives(""c"", 1)", "fso.Drives.Item()", "fso.Drives.Count(1)", _
    "fi.Name(1)", "fi.Size(1)", "fi.ParentFolder(1)", "fi.Copy()", "fi.OpenAsTextStream(1, 0, 1)", "fi.Delete(True, 1)", "fo.Name(1)", "fo.Files(""a.txt"", 1)", "fo.Files.Count(1)", "fo.Files.Item()", "fo.SubFolders.Add()", "fo.IsRootFolder(1)", "fo.CreateTextFile()", "fo.Drive.FreeSpace(1)", _
    "d.Count(1)", "d.Keys()(0)", "d.Items()(0)", "d.RemoveAll(1)", "d.Remove()", "d.Remove(""k"", 2)", "d.Exists()", "d.CompareMode(1)", "d.Key(""k"")", "d.Key()", "d.Item(""k"", 1)", "d.Item(1, 2, 3)", "d()", "d(""k"", 1)", "d.Add(1, 2, 3)", _
    "re.Test()", "re.Test(""a"", ""b"")", "re.Replace(""a"")", "re.Replace(""a"", ""b"", ""c"")", "re.Execute()", "re.Execute(""a"", 1)", "re.Pattern(1)", "re.Global(1)", "ma.Count(1)", "ma.Item()", "ma()", "ma(0, 1)", "ma.Item(0, 1)", "ma(0)(1)", "ma(0).Value(1)", "ma(0).FirstIndex(1)", "ma(0).SubMatches(0, 1)", "ma(0).SubMatches.Count(1)", "ma(5)", "ma(-1)", "ma(""0"")", "ma(0.6)", "ma(0).SubMatches(9)", "ma(0).SubMatches(-1)", _
    "sh.ExpandEnvironmentStrings()", "sh.ExpandEnvironmentStrings(""a"", ""b"")", "sh.CurrentDirectory(1)", "sh.SpecialFolders.Count(1)", "sh.SpecialFolders(1, 2)", "sh.Environment(""Process"", 1)", "sh.Environment(""Process"").Item()", "sh.RegRead()", "sh.RegRead(""a"", ""b"")", "sh.RegWrite(""a"")", "sh.Exec()", "sh.Exec(""a"", ""b"")", "sh.Run()", "sh.Run(""a"", 1, True, 1)", "sh.CreateShortcut()", "sh.AppActivate()", "sh.SendKeys()", _
    "ou.Write(""a"", ""b"")", "ou.WriteLine(""a"", ""b"")", "ou.WriteBlankLines()", "ou.Line(1)", "WScript.StdIn.Read()", "WScript.Arguments.Count(1)", "WScript.Arguments.Length", "WScript.Arguments.Item()", "WScript.Arguments(0, 1)", "WScript.Arguments(99)", "WScript.Arguments(-1)", "WScript.Arguments(""0"")", "WScript.Arguments(""x"")", "WScript.Arguments.Named(""a"", ""b"")", "WScript.Arguments.Named(1)", "WScript.Arguments.Named.Exists()", "WScript.Arguments.Named.Exists(""name"", 1)", "WScript.Arguments.Named.Count(1)", "WScript.Arguments.Unnamed(99)", "WScript.Arguments.Unnamed.Count(1)", _
    "WScript.Name(1)", "WScript.Version(1)", "WScript.ScriptName(1)", "WScript.Sleep()", "WScript.Sleep(1, 2)", "WScript.Sleep(""x"")", "WScript.CreateObject()", "WScript.CreateObject(""a"", ""b"", ""c"")", "WScript.GetObject()", "WScript.ConnectObject(d)", "WScript.DisconnectObject()", "WScript.NoSuch", "WScript.NoSuch(1)", "ou.NoSuch", "d.NoSuch(1)", "ma.NoSuch", "ma(0).NoSuch", "fi.NoSuch", "fo.NoSuch(1)", "re.NoSuch")
    S "r = " & k
Next
For Each k In Array("d.Keys(0)", "d.Items(0)", "ma(0).SubMatches()", "WScript.StdIn.ReadLine(1)", "WScript.Arguments()", "WScript.Arguments.Named()", "WScript.Arguments.Unnamed()")
    OnPurpose "r = " & k
Next

Title "setting what cannot be set"
For Each k In Array("fi.Size = 1", "fi.Path = ""x""", "fi.Type = ""x""", "fi.DateCreated = Now", "fi.ParentFolder = 1", "fi.NoSuch = 1", "fi.Attributes = ""x""", "fi.Attributes = Null", "fi.Attributes = -1", "fi.Name = Null", "Set fi.Name = d", "Set fi.Size = d", "fo.Files = 1", "fo.IsRootFolder = 1", "fo.NoSuch = 1", "fso.NoSuch = 1", "fso.Drives.Count = 1", "fso.Drives(""c"") = 1", "fso.GetTempName = 1", _
    "d.Count = 1", "d.NoSuch = 1", "Set d.NoSuch = d", "d.CompareMode = 1", "d.CompareMode = ""x""", "d.CompareMode = 9", "d.Keys = 1", "d.Exists = 1", "d.Key(""nosuch"") = 1", "d.Key(""k"") = ""k""", "Set d.Key(""k"") = d", "d.Key = 1", "d.Item = 1", "d = 1 : Set d = CreateObject(""Scripting.Dictionary"")", _
    "re.NoSuch = 1", "re.Global = ""x""", "re.Global = 5 : r = re.Global", "re.Global = Null", "re.Global = Empty : r = re.Global", "re.Pattern = 5 : r = re.Pattern", "re.Pattern = Null", "re.Pattern = Empty : r = re.Pattern", "Set re.Pattern = d", "Set re.Pattern = re", "re.Pattern = Array(1)", "re.Test = 1", "ma.Count = 1", "ma(0) = 1", "ma(0).Value = 1", "ma(0).SubMatches(0) = 1", _
    "sh.NoSuch = 1", "Set sh.NoSuch = d", "sh.CurrentDirectory = Null", "sh.CurrentDirectory = 5", "sh.SpecialFolders = 1", "sh.SpecialFolders(""Desktop"") = 1", "sh.Run = 1", _
    "WScript.Name = 1", "WScript.NoSuch = 1", "Set WScript.NoSuch = d", "WScript.Arguments = 1", "WScript.Arguments(0) = 1", "WScript.Arguments.Named(""name"") = 1", "WScript.StdOut = 1", "WScript.Interactive = ""x""", "WScript.Interactive = True : r = WScript.Interactive", "ou.Line = 1", "ou.NoSuch = 1", "ou.Write = 1", "Set ou.Line = d")
    S k
Next
OnPurpose "WScript.Arguments.Count = 1"

Title "errors from COM"
For Each k In Array("fso.NoSuch", "fso.NoSuch(1)", "fso.GetFile", "fso.GetFile(1, 2)", "fso.FileExists", "d.Item", "d.Add(1)", "d.Exists(1, 2)", "sh.Popup", "sh.NoSuch = 1", "fso.Drives.Count = 1", "d.Count = 5", "fso(1)", "sh(1)", "d(1)(2)", "CreateObject(""ADODB.Connection"").Open(""nonsense"")", "CreateObject(""ADODB.Stream"").Read", "CreateObject(""MSXML2.DOMDocument.6.0"").documentElement.x", "GetObject(""nonsense:x"")", "GetObject(""c:\nosuch.xls"")", "GetObject("""", ""nonsense"")", "GetObject(, ""nonsense"")", "CreateObject("""")", "CreateObject(Null)", "CreateObject(5)", "CreateObject(""Scripting.Dictionary"", ""."").Count")
    S "r = " & k
Next
If fso.FolderExists(tmp) Then fso.DeleteFolder tmp, True
WScript.Echo "cleaned up: " & CStr(Not fso.FolderExists(tmp))
