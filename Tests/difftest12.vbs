' difftest12.vbs

' Round 12 -- whole scripts, run one by one: when objects are destroyed, what Quit does,
' exit codes, and the line and column an error is reported at.
' The little scripts are written to the temporary folder and removed again.
' run_tests.abs runs this pair and compares the two; by hand it is
'   cscript //nologo difftest12.vbs > vbs12.txt
'   amber.exe difftest12.abs > abs12.txt
Option Explicit
Dim fso, sh, re, file, k, head, x, feed, many, ini
feed = ""
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
Set re = New RegExp : re.Pattern = "\((\d+), (\d+)\)"
file = fso.GetSpecialFolder(2).Path & "\child12." & fso.GetExtensionName(WScript.ScriptName)

' Runs a script; shows what it prints, where an error is, and how it ends. After an
' error it ends with "error": cscript gives exit code 0 then, and Amber 1.
Sub Child(title, code)
    Dim t, e, all, l, m, out, at
    Set t = fso.CreateTextFile(file, True)
    t.Write Replace(code, "|", vbCrLf)
    t.Close
    Set e = sh.Exec("cmd /s /c """ & Command() & " """ & file & """ 2>&1""")
    If feed <> "" Then e.StdIn.Write feed
    e.StdIn.Close
    all = "" : If Not e.StdOut.AtEndOfStream Then all = e.StdOut.ReadAll
    Do While e.Status = 0
        WScript.Sleep 5
    Loop
    out = "" : at = ""
    For Each l In Split(all, vbCrLf)
        If Left(l, 8) = "Script:" & vbTab Then
        ElseIf InStr(1, l, "child12.", 1) > 0 Then
            Set m = re.Execute(l)
            If m.Count > 0 Then
                out = out & " (error at " & m(0).SubMatches(0) & "," & m(0).SubMatches(1) & ")"
            Else
                out = out & " (stopped)"
            End If
        ElseIf Left(l, 6) = "Line:" & vbTab Then
            out = out & " (error at " & Mid(l, 7)
        ElseIf Left(l, 6) = "Char:" & vbTab Then
            out = out & "," & Mid(l, 7) & ")"
        ElseIf Left(l, 7) <> "Error:" & vbTab And Left(l, 6) <> "Code:" & vbTab And Left(l, 8) <> "Source:" & vbTab And l <> "" Then
            out = out & " " & l
        End If
    Next
    at = CStr(e.ExitCode)
    If InStr(out, " (error at ") > 0 Or InStr(out, " (stopped)") > 0 Then at = "error"
    WScript.Echo title & "  ->  " & at & ":" & out
End Sub
Function Command
    Command = "cscript.exe //nologo"
End Function

head = "Class Thing|Public n|Public o|Private Sub Class_Terminate|WScript.Echo ""~"" & n|End Sub|Public Sub Go|WScript.Echo ""go "" & n|End Sub|End Class|Function Mk(n)|Set Mk = New Thing|Mk.n = n|End Function|"

WScript.Echo "=== the end of a script ==="
Child "three objects", head & "Dim a, b, c|Set a = Mk(""a"")|Set c = Mk(""c"")|Set b = Mk(""b"")"
Child "three objects, in the order of Dim", head & "Dim a, b, c|Set b = Mk(""b"")|Set a = Mk(""a"")|Set c = Mk(""c"")"
Child "not declared", head & "Set z = Mk(""z"")|Set y = Mk(""y"")|Set z2 = Mk(""z2"")"
Child "objects in objects", head & "Dim a, b|Set a = Mk(""a"")|Set b = Mk(""b"")|Set a.o = Mk(""in a"")|Set b.o = Mk(""in b"")"
Child "objects in an array", head & "Dim a(2), b|Set a(2) = Mk(""2"")|Set b = Mk(""b"")|Set a(0) = Mk(""0"")|Set a(1) = Mk(""1"")"
Child "a circle", head & "Dim a, b|Set a = Mk(""a"")|Set b = Mk(""b"")|Set a.o = b|Set b.o = a"
Child "a circle nobody holds", head & "Dim a, b, c|Set a = Mk(""a"")|Set b = Mk(""b"")|Set c = Mk(""c"")|Set a.o = b|Set b.o = a|Set a = Nothing|Set b = Nothing|WScript.Echo ""end"""
Child "with Quit", head & "Dim a, b, c|Set a = Mk(""a"")|Set c = Mk(""c"")|Set b = Mk(""b"")|WScript.Quit 3"
Child "with an error", head & "Dim a, b|Set b = Mk(""b"")|Set a = Mk(""a"")|x = 1 / 0|WScript.Echo ""not here"""
Child "with an error in a Sub", head & "Dim a|Set a = Mk(""a"")|Sub S|Dim p, q|Set q = Mk(""q"")|Set p = Mk(""p"")|T|End Sub|Sub T|Dim r|Set r = Mk(""r"")|x = 1 / 0|End Sub|S"
Child "with Quit in a Sub", head & "Dim a|Set a = Mk(""a"")|Sub S|Dim p, q|Set q = Mk(""q"")|Set p = Mk(""p"")|T|End Sub|Sub T|Dim r|Set r = Mk(""r"")|WScript.Quit 4|End Sub|S"
Child "with Quit in a method", "Class D|Public n|Private Sub Class_Terminate|WScript.Echo ""~"" & n|End Sub|Public Sub Leave|Dim r|Set r = New D|r.n = ""r""|WScript.Quit 5|End Sub|End Class|Dim a|Set a = New D|a.n = ""a""|a.Leave"
Child "with Quit in Class_Initialize", "Class D|Private Sub Class_Initialize|WScript.Quit 6|End Sub|Private Sub Class_Terminate|WScript.Echo ""~""|End Sub|End Class|Dim a|Set a = New D|WScript.Echo ""not here"""
Child "with Quit in Class_Terminate", "Class D|Private Sub Class_Terminate|WScript.Echo ""~""|WScript.Quit 7|End Sub|End Class|Dim a, b|Set a = New D|Set b = New D|Set a = Nothing|WScript.Echo ""not here"""
Child "(on purpose) with Quit in Class_Terminate at the end", "Class D|Public n|Private Sub Class_Terminate|WScript.Echo ""~"" & n|WScript.Quit n|End Sub|End Class|Dim a, b|Set a = New D|a.n = 7|Set b = New D|b.n = 8"
Child "an error in Class_Terminate", "Class D|Private Sub Class_Terminate|WScript.Echo ""~""|x = 1 / 0|WScript.Echo ""not here""|End Sub|End Class|Dim a|Set a = New D|Set a = Nothing|WScript.Echo ""after"""
Child "an error in Class_Terminate at the end", "Class D|Private Sub Class_Terminate|WScript.Echo ""~""|x = 1 / 0|WScript.Echo ""not here""|End Sub|End Class|Dim a, b|Set a = New D|Set b = New D|WScript.Echo ""last"""
Child "an error in Class_Terminate, Resume Next", "Class D|Private Sub Class_Terminate|WScript.Echo ""~""|x = 1 / 0|End Sub|End Class|On Error Resume Next|Dim a|Set a = New D|Set a = Nothing|WScript.Echo ""after "" & Err.Number"
Child "(on purpose) new objects in Class_Terminate", "Class D|Public n|Private Sub Class_Terminate|WScript.Echo ""~"" & n|If n < 3 Then|Set k = New D|k.n = n + 1|End If|End Sub|End Class|Dim a, k|Set a = New D|a.n = 1"
Child "Class_Terminate looks at others", "Class D|Public n|Private Sub Class_Terminate|WScript.Echo ""~"" & n & TypeName(a) & TypeName(b)|End Sub|End Class|Dim a, b|Set a = New D|a.n = 1|Set b = New D|b.n = 2"
Child "(on purpose) saved by Class_Terminate", "Class D|Public n|Private Sub Class_Terminate|WScript.Echo ""~"" & n|Set keep = Me|End Sub|End Class|Dim a, keep|Set a = New D|a.n = 1|Set a = Nothing|WScript.Echo TypeName(keep)|WScript.Echo keep.n"

WScript.Echo "=== in between ==="
Child "the locals of a Sub", head & "Sub S|Dim p, q, r|Set r = Mk(""r"")|Set p = Mk(""p"")|Set q = Mk(""q"")|End Sub|S|WScript.Echo ""after"""
Child "arguments", head & "Sub S(p, ByVal q)|Dim r|Set r = Mk(""r"")|WScript.Echo ""in""|End Sub|S Mk(""p""), Mk(""q"")|WScript.Echo ""after"""
Child "a function result nobody wants", head & "Mk ""x""|WScript.Echo ""after""|Mk(""y"").Go|WScript.Echo ""after"""
Child "a result used in a sum", head & "WScript.Echo ""<"" & Mk(""x"").n & "">""|WScript.Echo ""after"""
Child "an array of objects goes", head & "Sub S|Dim t(2)|Set t(2) = Mk(""2"")|Set t(0) = Mk(""0"")|Set t(1) = Mk(""1"")|End Sub|S|WScript.Echo ""after"""
Child "Erase", head & "Dim t(2)|Set t(2) = Mk(""2"")|Set t(0) = Mk(""0"")|Set t(1) = Mk(""1"")|Erase t|WScript.Echo ""after"""
Child "ReDim", head & "Dim t()|ReDim t(2)|Set t(2) = Mk(""2"")|Set t(0) = Mk(""0"")|Set t(1) = Mk(""1"")|ReDim Preserve t(1)|WScript.Echo ""kept""|ReDim t(1)|WScript.Echo ""after"""
Child "a variable gets another object", head & "Dim a|Set a = Mk(""1"")|Set a = Mk(""2"")|WScript.Echo ""two""|a = 5|WScript.Echo ""after"""
Child "With", head & "With Mk(""w"")|.Go|WScript.Echo ""in""|End With|WScript.Echo ""after"""
Child "For Each over new objects", head & "Dim x|For Each x In Array(Mk(""1""), Mk(""2""))|x.Go|Next|WScript.Echo ""after"""
Child "a Dictionary goes", head & "Dim d|Set d = CreateObject(""Scripting.Dictionary"")|d.Add ""b"", Mk(""b"")|d.Add ""a"", Mk(""a"")|d.Remove ""b""|WScript.Echo ""removed""|d.Add ""c"", Mk(""c"")|d.RemoveAll|WScript.Echo ""after"""
Child "a Dictionary at the end", head & "Dim d|Set d = CreateObject(""Scripting.Dictionary"")|d.Add ""b"", Mk(""b"")|d.Add ""a"", Mk(""a"")"
Child "Execute", head & "Execute ""Set z = Mk(1)""|WScript.Echo TypeName(z)|Sub S|Execute ""Dim q : Set q = Mk(2)""|WScript.Echo ""in""|End Sub|S|WScript.Echo ""after"""
Child "ByRef Set Nothing", head & "Sub S(p)|Set p = Nothing|WScript.Echo ""in""|End Sub|Dim a|Set a = Mk(""a"")|S a|WScript.Echo ""after"""
Child "returned from a function", head & "Function F|Dim l|Set l = Mk(""l"")|Set F = Mk(""f"")|End Function|Dim a|Set a = F|WScript.Echo ""after"""
Child "an error caught by the caller", head & "Sub S|Dim l|Set l = Mk(""l"")|x = 1 / 0|End Sub|On Error Resume Next|S|WScript.Echo ""after "" & Err.Number"

WScript.Echo "=== objects without a name ==="
head = head & "Function Say(t)|WScript.Echo t|Say = t|End Function|"
Child "in an assignment", head & "x = Mk(""t"").n & Say(""more"")|Say ""next"""
Child "two in an assignment", head & "x = Mk(""1"").n & Mk(""2"").n & Say(""more"")|Say ""next"""
Child "as an object, in an assignment", head & "Set x = Mk(""1"")|x.o = Mk(""2"").n & Say(""more"")|Say ""next"""
Child "in a chain", head & "Function Both|Set Both = Mk(""out"")|Set Both.o = Mk(""in"")|End Function|x = Both.o.n & Say(""more"")|Say ""next"""
Child "a chain that gets a name", head & "Set a = Mk(""out"")|Set a.o = Mk(""in"")|Set a = a.o|Say a.n|Say ""next"""
Child "in an If", head & "If Mk(""t"").n = ""t"" Then|Say ""in""|End If|Say ""next"""
Child "in an If on one line", head & "If Mk(""t"").n = ""t"" Then Say ""in""|Say ""next"""
Child "in an If that does not hold", head & "If Mk(""t"").n = ""x"" Then|Say ""in""|Else|Say ""else""|End If|Say ""next"""
Child "in an ElseIf", head & "If Mk(""a"").n = ""b"" Then|Say ""no""|ElseIf Mk(""t"").n = ""t"" Then|Say ""in""|End If|Say ""next"""
Child "in a Do While", head & "i = 1|Do While Mk(""t"" & i).n <> ""t3""|Say ""in""|i = i + 1|Loop|Say ""next"""
Child "in a Loop Until", head & "i = 1|Do|Say ""in""|i = i + 1|Loop Until Mk(""t"" & i).n = ""t3""|Say ""next"""
Child "in a While", head & "i = 1|While Mk(""t"" & i).n <> ""t3""|Say ""in""|i = i + 1|Wend|Say ""next"""
Child "in a For", head & "For i = Len(Mk(""a"").n) To Len(Mk(""tt"").n) Step Len(Mk(""s"").n)|Say i|Next|Say ""next"""
Child "in a For Each", head & "For Each i In Array(Mk(""t"").n, 2)|Say i|Next|Say ""next"""
Child "in a Select Case", head & "Select Case Mk(""t"").n|Case Mk(""c"").n|Say ""no""|Case ""t""|Say ""yes""|End Select|Say ""next"""
Child "as an argument", head & "Sub S(a, b)|Say ""in "" & a & b|End Sub|S Mk(""t"").n, Say(""arg"")|Say ""next"""
Child "as an object argument", head & "Sub S(a, b)|Say ""in "" & a.n & b|End Sub|S Mk(""t""), Say(""arg"")|Say ""next"""
Child "as an argument by value", head & "Sub S(ByVal a, b)|Say ""in "" & a.n & b|Set a = Nothing|Say ""gone""|End Sub|S Mk(""t""), Say(""arg"")|Say ""next"""
Child "in a With", head & "With Mk(""w"")|Say .n & Mk(""t"").n|Say ""in""|End With|Say ""next"""
Child "in a function", head & "Function F|F = Mk(""t"").n & Say(""in F"")|Say ""end F""|End Function|x = F & Say(""after F"")|Say ""next"""
Child "as an index", head & "Dim t(3)|t(Len(Mk(""t"").n)) = Say(""v"")|Say ""next"""
Child "on a line with colons", head & "x = Mk(""1"").n : x = Mk(""2"").n : Say ""next"""
Child "with an error", head & "On Error Resume Next|x = Mk(""t"").n & (1 / 0)|Say ""next "" & Err.Number"
Child "in Eval", head & "x = Eval(""Mk(""""t"""").n"") & Say(""more"")|Say ""next"""
Child "in Execute", head & "Execute ""x = Mk(""""t"""").n : Say """"in"""""" & Say("""")|Say ""next"""
Child "New without a name", "Class D|Private Sub Class_Terminate|WScript.Echo ""~""|End Sub|End Class|x = TypeName(New D) & VarType(New D)|WScript.Echo x"
Child "a comparison with Is", head & "WScript.Echo CStr(Mk(""1"") Is Mk(""2""))|Say ""next"""
Child "an array of new objects", head & "x = UBound(Array(Mk(""1""), Mk(""2"")))|Say ""next"""
Child "New as an argument", head & "x = TypeName(New Thing) & Say(""more"")|Say ""next"""
Child "New in an array", head & "Dim t|t = Array(New Thing, New Thing)|t(0).n = 1 : t(1).n = 2|Say ""made""|t = 5|Say ""next"""
Child "New for a Sub", head & "Sub S(a, b)|a.n = ""t""|Say ""in"" & b|End Sub|S New Thing, Say(""arg"")|Say ""next"""
Child "New for a Sub that lets go of it", head & "Sub S(a)|a.n = ""t""|Set a = Nothing|Say ""in""|End Sub|S New Thing|Say ""next"""
Child "a result for a function", head & "Function F(a)|F = a.n|End Function|x = F(Mk(""t"")) & Say(""more"")|Say ""next"""
Child "a result for a function that lets go of it", head & "Function F(a)|F = a.n|Set a = Nothing|Say ""in""|End Function|x = F(Mk(""t"")) & Say(""more"")|Say ""next"""
Child "a result for a method", head & "Class Host|Public Function F(a)|F = a.n|End Function|End Class|Set h = New Host|x = h.F(Mk(""t"")) & Say(""more"")|Say ""next"""
Child "the result of a property", head & "Class Host|Public Property Get Made|Set Made = Mk(""t"")|End Property|End Class|Set h = New Host|x = h.Made.n & Say(""more"")|Say ""next"""
Child "a result that somebody else holds", head & "Set g = Mk(""g"")|Function Held|Set Held = g|End Function|Function Drop|Set g = Nothing|Drop = Say(""dropped"")|End Function|x = Held.n & Drop & Say(""more"")|Say ""next"""
Child "a chain in a With", head & "Function Both|Set Both = Mk(""out"")|Set Both.o = Mk(""in"")|End Function|With Both.o|Say .n|End With|Say ""next"""
Child "a chain in a For Each", head & "Set d = CreateObject(""Scripting.Dictionary"")|d.Add ""k"", 1|Function Both|Set Both = Mk(""out"")|Set Both.o = d|End Function|For Each k In Both.o|Say k|Next|Say ""next"""
Child "in a Select Case that finds nothing", head & "Select Case Mk(""t"").n|Case Mk(""c"").n|Say ""no""|End Select|Say ""next"""

WScript.Echo "=== the fields of an object ==="
many = "Class Many|Public a, b, c|Private d|Public e(2)|Public Sub Fill|Set c = Mk(""c"")|Set a = Mk(""a"")|Set d = Mk(""d"")|Set b = Mk(""b"")|Set e(1) = Mk(""e1"")|Set e(0) = Mk(""e0"")|End Sub|Private Sub Class_Terminate|WScript.Echo ""~many""|End Sub|End Class|"
Child "set to Nothing", head & many & "Dim m|Set m = New Many|m.Fill|Set m = Nothing|Say ""next"""
Child "at the end", head & many & "Dim m|Set m = New Many|m.Fill|Say ""last"""
Child "a list", head & "Dim first, i, n|For i = 3 To 1 Step -1|Set n = Mk(i)|If i < 3 Then Set n.o = first|Set first = n|Next|Set n = Nothing|Say ""made""|Set first = Nothing|Say ""next"""

WScript.Echo "=== errors that are caught, and how it goes on ==="
Child "in Class_Initialize", "Class D|Private Sub Class_Initialize|WScript.Echo ""+""|x = 1 / 0|WScript.Echo ""not here""|End Sub|Private Sub Class_Terminate|WScript.Echo ""~""|End Sub|End Class|Set a = New D|WScript.Echo ""after"""
Child "in Class_Initialize, Resume Next outside", "Class D|Private Sub Class_Initialize|WScript.Echo ""+""|x = 1 / 0|WScript.Echo ""not here""|End Sub|Private Sub Class_Terminate|WScript.Echo ""~""|End Sub|End Class|On Error Resume Next|Set a = New D|WScript.Echo ""after "" & Err.Number & TypeName(a)"
Child "in Class_Initialize, Resume Next inside", "Class D|Private Sub Class_Initialize|On Error Resume Next|x = 1 / 0|WScript.Echo ""+""|End Sub|End Class|Set a = New D|WScript.Echo ""after "" & Err.Number & TypeName(a)"
ini = "Class D|Public n, m|Private Sub Class_Initialize|n = 1|x = 1 / 0|m = 2|End Sub|Private Sub Class_Terminate|WScript.Echo ""~""|End Sub|End Class|"
Child "in Class_Initialize, what it did", ini & "On Error Resume Next|Set a = New D|WScript.Echo Err.Number & "" "" & a.n & TypeName(a.m)"
Child "in Class_Initialize, New in a Sub", ini & "Sub S|Dim a|Set a = New D|WScript.Echo ""S goes on""|End Sub|S|WScript.Echo ""after"""
Child "in Class_Initialize, New in a Sub, Resume Next outside", ini & "Sub S|Dim a|Set a = New D|WScript.Echo ""S goes on "" & Err.Number & TypeName(a)|End Sub|On Error Resume Next|S|WScript.Echo ""after "" & Err.Number"
Child "in Class_Initialize, New in a Sub with Resume Next", ini & "Sub S|On Error Resume Next|Dim a|Set a = New D|WScript.Echo ""S goes on "" & Err.Number & TypeName(a)|End Sub|S|WScript.Echo ""after"""
Child "in Class_Initialize, New in a Function, Resume Next outside", ini & "Function F|Set F = New D|WScript.Echo ""F goes on""|End Function|On Error Resume Next|Set a = F|WScript.Echo ""after "" & Err.Number & TypeName(a)"
Child "in Class_Initialize, New as an argument, Resume Next outside", ini & "Sub S(p)|WScript.Echo ""in S "" & TypeName(p)|End Sub|On Error Resume Next|S New D|WScript.Echo ""after "" & Err.Number"
Child "in Class_Initialize, With New, Resume Next outside", ini & "On Error Resume Next|With New D|WScript.Echo ""in "" & .n|End With|WScript.Echo ""after "" & Err.Number"
Child "in Class_Initialize of a part, Resume Next outside", ini & "Class O|Public part, m|Private Sub Class_Initialize|Set part = New D|m = 2|End Sub|End Class|On Error Resume Next|Set a = New O|WScript.Echo ""after "" & Err.Number & TypeName(a) & TypeName(a.part) & a.m"
Child "in Class_Initialize, New in Execute, Resume Next outside", ini & "On Error Resume Next|Execute ""Set a = New D : WScript.Echo 2""|WScript.Echo ""after "" & Err.Number & TypeName(a)"
Child "in Class_Initialize, New in Eval, Resume Next outside", ini & "On Error Resume Next|Set a = Eval(""New D"")|WScript.Echo ""after "" & Err.Number & TypeName(a)"
Child "in Class_Terminate of a local, Resume Next outside", "Class D|Private Sub Class_Terminate|x = 1 / 0|WScript.Echo ""not here""|End Sub|End Class|Sub S|Dim a|Set a = New D|WScript.Echo ""in S""|End Sub|On Error Resume Next|S|WScript.Echo ""after "" & Err.Number"
Child "two Subs deep", "Sub A|B|WScript.Echo ""A goes on""|End Sub|Sub B|x = 1 / 0|WScript.Echo ""B goes on""|End Sub|On Error Resume Next|A|WScript.Echo ""after "" & Err.Number"
Child "Resume Next in the Sub between", "Sub A|On Error Resume Next|B|WScript.Echo ""A goes on "" & Err.Number|End Sub|Sub B|x = 1 / 0|WScript.Echo ""B goes on""|End Sub|A|WScript.Echo ""after "" & Err.Number|x = 1 / 0|WScript.Echo ""not here"""
Child "GoTo 0 in a Sub", "Sub A|On Error GoTo 0|x = 1 / 0|WScript.Echo ""not here""|End Sub|On Error Resume Next|A|WScript.Echo ""after "" & Err.Number|x = CInt(""a"")|WScript.Echo Err.Number"
Child "in an argument", "Sub A(p)|WScript.Echo ""in "" & p|End Sub|On Error Resume Next|A 1 / 0|WScript.Echo ""after "" & Err.Number"
Child "in an If", "On Error Resume Next|If 1 / 0 Then|WScript.Echo ""then""|Else|WScript.Echo ""else""|End If|WScript.Echo ""after "" & Err.Number"
Child "in an If on one line", "On Error Resume Next|If 1 / 0 Then WScript.Echo ""then"" Else WScript.Echo ""else""|WScript.Echo ""after "" & Err.Number"
Child "in an ElseIf", "On Error Resume Next|If False Then|WScript.Echo ""then""|ElseIf 1 / 0 Then|WScript.Echo ""elseif""|Else|WScript.Echo ""else""|End If|WScript.Echo ""after "" & Err.Number"
Child "in a Do While", "On Error Resume Next|n = 0|Do While 1 / 0|n = n + 1|WScript.Echo ""in"" & n|If n > 2 Then Exit Do|Loop|WScript.Echo ""after "" & Err.Number"
Child "in a Loop Until", "On Error Resume Next|n = 0|Do|n = n + 1|WScript.Echo ""in"" & n|If n > 2 Then Exit Do|Loop Until 1 / 0|WScript.Echo ""after "" & Err.Number"
Child "in a While", "On Error Resume Next|n = 0|While 1 / 0|n = n + 1|WScript.Echo ""in"" & n|If n > 2 Then WScript.Quit|Wend|WScript.Echo ""after "" & Err.Number"
Child "in a For", "On Error Resume Next|For i = 1 To 1 / 0|WScript.Echo ""in "" & i|Next|WScript.Echo ""after "" & Err.Number & TypeName(i)"
Child "in the start of a For", "On Error Resume Next|i = 7|For i = CInt(""a"") To 2|WScript.Echo ""in "" & i|Next|WScript.Echo ""after "" & Err.Number & TypeName(i) & i"
Child "in a For Each", "On Error Resume Next|For Each i In 5|WScript.Echo ""in "" & TypeName(i)|Next|WScript.Echo ""after "" & Err.Number"
Child "in a For Each over Nothing", "On Error Resume Next|For Each i In Nothing|WScript.Echo ""in "" & TypeName(i)|Next|WScript.Echo ""after "" & Err.Number"
Child "in a For Each over an array without elements", "On Error Resume Next|Dim t()|For Each i In t|WScript.Echo ""in "" & TypeName(i)|Next|WScript.Echo ""after "" & Err.Number"
Child "in a Select Case", "On Error Resume Next|Select Case 1 / 0|Case 1|WScript.Echo ""1""|Case Else|WScript.Echo ""else""|End Select|WScript.Echo ""after "" & Err.Number"
Child "in a Case", "On Error Resume Next|Select Case 1|Case 1 / 0|WScript.Echo ""1""|Case 1|WScript.Echo ""2""|Case Else|WScript.Echo ""else""|End Select|WScript.Echo ""after "" & Err.Number"
Child "in the body of a loop", "On Error Resume Next|For i = 1 To 3|x = 1 / (i - 2)|WScript.Echo i & "" "" & Err.Number|Err.Clear|Next"
Child "in a function in a loop", "Function F(n)|F = 1 / (n - 2)|End Function|On Error Resume Next|For i = 1 To 3|x = ""old"" : x = F(i)|WScript.Echo x & "" "" & Err.Number|Err.Clear|Next"
Child "a function that has a result already", "Function F|F = 1|x = 1 / 0|F = 2|End Function|On Error Resume Next|y = 0 : y = F|WScript.Echo y & "" "" & Err.Number"
Child "in Execute", "On Error Resume Next|Execute ""WScript.Echo 1 : x = 1 / 0 : WScript.Echo 2""|WScript.Echo ""after "" & Err.Number"
Child "a mistake in Execute", "On Error Resume Next|Execute ""WScript.Echo 1 : x = = 2""|WScript.Echo ""after "" & Err.Number"
Child "Resume Next in Execute", "Execute ""On Error Resume Next""|x = 1 / 0|WScript.Echo ""after "" & Err.Number"
Child "Resume Next in Execute in a Sub", "Sub A|Execute ""On Error Resume Next""|x = 1 / 0|WScript.Echo ""after "" & Err.Number|End Sub|A"
Child "Err after the Sub that caught it", "Sub A|On Error Resume Next|x = 1 / 0|End Sub|A|WScript.Echo Err.Number"
Child "Err and another On Error", "On Error Resume Next|x = 1 / 0|On Error Resume Next|WScript.Echo Err.Number|x = 1 / 0|On Error GoTo 0|WScript.Echo Err.Number"
Child "Err and Exit Sub", "Sub A|On Error Resume Next|x = 1 / 0|Exit Sub|End Sub|A|WScript.Echo Err.Number"
Child "Err after a Sub that works", "Sub A|WScript.Echo ""A "" & Err.Number|End Sub|On Error Resume Next|x = 1 / 0|A|WScript.Echo Err.Number"
Child "Err.Raise in a function", "Function F|Err.Raise 1234, ""me"", ""text""|End Function|On Error Resume Next|x = F|WScript.Echo Err.Number & Err.Source & Err.Description"
Child "Err.Raise again", "Sub A|On Error Resume Next|x = 1 / 0|n = Err.Number|On Error GoTo 0|Err.Raise n|End Sub|On Error Resume Next|A|WScript.Echo Err.Number"
Child "an object that is Nothing", "On Error Resume Next|Set a = Nothing|a.b = 1|WScript.Echo Err.Number|Err.Clear|a.b.c = 1|WScript.Echo Err.Number|Err.Clear|x = a.b|WScript.Echo Err.Number"
Child "a call that is not there", "On Error Resume Next|NoSuch 1|WScript.Echo Err.Number|Err.Clear|x = NoSuch(1)|WScript.Echo Err.Number|Err.Clear|x = NoSuch.y|WScript.Echo Err.Number"

WScript.Echo "=== Execute and where names live ==="
Child "a variable of Execute in a Sub", "Sub S|Execute ""Dim q : q = 5""|WScript.Echo q|End Sub|S|WScript.Echo TypeName(q)"
Child "one that is not declared", "Sub S|Execute ""q = 5""|WScript.Echo q|End Sub|S|WScript.Echo TypeName(q)"
Child "a procedure", "Sub S|Execute ""Sub T : WScript.Echo """"T"""" : End Sub""|T|End Sub|S|On Error Resume Next|T|WScript.Echo Err.Number"
Child "a procedure, twice", "Sub S(n)|Execute ""Function T : T = "" & n & "" : End Function""|WScript.Echo T|End Sub|S 1|S 2"
Child "(on purpose) a class", "Sub S|Execute ""Class C : Public n : End Class""|Set o = New C|WScript.Echo TypeName(o)|End Sub|S|On Error Resume Next|Set o = Nothing : Set o = New C|WScript.Echo Err.Number & TypeName(o)"
Child "a constant", "Sub S|Execute ""Const k = 5""|WScript.Echo k|End Sub|S|WScript.Echo TypeName(k)"
Child "ExecuteGlobal in a Sub", "Sub S|ExecuteGlobal ""Const K = 5 : Dim v : v = 6 : Sub T : WScript.Echo K & v : End Sub : Class C : Public n : End Class""|T|End Sub|S|T|WScript.Echo K & v & TypeName(New C)"
Child "ExecuteGlobal sees no locals", "Sub S|Dim q : q = 5|ExecuteGlobal ""WScript.Echo TypeName(q)""|Execute ""WScript.Echo TypeName(q)""|WScript.Echo Eval(""q"")|End Sub|S"
Child "(on purpose) a procedure from Execute that calls itself", "Sub S|Execute ""Function T(n) : If n < 2 Then T = 1 Else T = n * T(n - 1)"" & vbLf & ""End Function""|WScript.Echo T(5)|End Sub|S"
Child "a procedure from Execute and the locals around it", "Sub S|Dim q : q = 5|Execute ""Sub T : WScript.Echo TypeName(q) : End Sub""|T|End Sub|S"
Child "Execute in a method", "Class C|Private p|Public Sub S|p = 3|Execute ""p = p + 1 : Dim q : q = p""|WScript.Echo p & q|End Sub|End Class|Set o = New C|o.S"
Child "a procedure that is there already", "Sub T|WScript.Echo ""old""|End Sub|Execute ""Sub T : WScript.Echo """"new"""" : End Sub""|T"
Child "(on purpose) a procedure instead of a variable", "T = 5|Execute ""Sub T : WScript.Echo """"new"""" : End Sub""|WScript.Echo TypeName(T)"

WScript.Echo "=== names that VBScript has given away already ==="
Child "assigned to", "year = 5|WScript.Echo year"
Child "counting", "For year = 1 To 2|WScript.Echo year|Next|WScript.Echo year"
Child "counting, with Resume Next", "On Error Resume Next|For year = 1 To 2|WScript.Echo ""in""|Next|WScript.Echo Err.Number"
Child "counting, with Option Explicit", "Option Explicit|For year = 1 To 2|WScript.Echo year|Next"
Child "For Each", "For Each left In Array(1, 2)|WScript.Echo left|Next"
Child "with Dim", "Dim year|year = 5|WScript.Echo year"
Child "with Dim further down", "year = 5|WScript.Echo year|Dim year"
Child "in a Sub", "Sub S|year = 5|WScript.Echo year|End Sub|S"
Child "counting in a Sub", "Sub S|For year = 1 To 2|WScript.Echo year|Next|End Sub|S"
Child "For Each in a Sub", "Sub S|For Each left In Array(1, 2)|WScript.Echo left|Next|End Sub|S"
Child "Dim in a Sub", "Sub S|Dim len|len = 3|WScript.Echo len|End Sub|S|WScript.Echo Len(""abc"")"
Child "as a parameter", "Sub S(year)|WScript.Echo year|year = 6|WScript.Echo year|End Sub|S 5"
Child "with Set", "Set left = CreateObject(""Scripting.Dictionary"")|WScript.Echo TypeName(left)"
Child "(on purpose) with ReDim", "ReDim left(2)|left(1) = 5|WScript.Echo left(1)"
Child "a function of one's own", "Function Left(s, n)|Left = ""mine""|End Function|WScript.Echo Left(""abc"", 1)"
Child "a variable called as a function", "Dim left|left = 5|WScript.Echo Left(""abc"", 1)"
Child "an array called as a function", "Dim left(2)|left(1) = 7|WScript.Echo Left(1)"
Child "date", "On Error Resume Next|date = 5|WScript.Echo Err.Number & TypeName(date)"
Child "(on purpose) a constant", "Const year = 5|WScript.Echo year"
Child "(on purpose) a class", "Class Year|Public n|End Class|Set o = New Year|WScript.Echo TypeName(o)"
Child "a field", "Class C|Public left|End Class|Set o = New C|o.left = 5|WScript.Echo o.left"
Child "a private field", "Class C|Private year|Public Sub S|year = 5|WScript.Echo year|End Sub|End Class|Set o = New C|o.S"
Child "not declared, in a method", "Class C|Public Sub S|year = 5|WScript.Echo year|End Sub|End Class|Set o = New C|o.S"
Child "in Execute", "Execute ""year = 5""|WScript.Echo year"
Child "in brackets", "WScript.Echo [Year](#1/2/2020#)|[year] = 5|WScript.Echo [year]"
Child "(on purpose) a constant of VBScript", "vbTab = 5|WScript.Echo vbTab"
Child "(on purpose) counting with a constant of VBScript", "For vbRed = 1 To 2|WScript.Echo vbRed|Next"
Child "Dim of a constant of VBScript", "Dim vbTab|vbTab = 5|WScript.Echo vbTab"
Child "(on purpose) a constant of one's own by that name", "Const vbTab = 5|WScript.Echo vbTab"
Child "Err", "Err = 5|WScript.Echo Err.Number"
Child "Dim Err", "Dim Err|Err = 5|WScript.Echo Err"
Child "a function without its arguments", "x = Left|WScript.Echo TypeName(x)"
Child "a Sub assigned to", "Sub S|End Sub|S = 5|WScript.Echo TypeName(S)"
Child "counting with a Sub", "Sub S|End Sub|For S = 1 To 2|WScript.Echo ""in""|Next"
Child "counting with a constant", "Const c = 1|For c = 1 To 2|WScript.Echo ""in""|Next"

WScript.Echo "=== input ==="
Child "ReadAll without input", "x = WScript.StdIn.ReadAll|WScript.Echo ""["" & x & ""]"""
Child "ReadAll after AtEndOfStream", "If WScript.StdIn.AtEndOfStream Then WScript.Echo ""end""|x = WScript.StdIn.ReadAll|WScript.Echo ""["" & x & ""]"""
Child "ReadLine without input", "x = WScript.StdIn.ReadLine|WScript.Echo ""["" & x & ""]"""
Child "Read without input", "x = WScript.StdIn.Read(1)|WScript.Echo ""["" & x & ""]"""
feed = "one" & vbCrLf & "two" & vbCrLf & vbCrLf & "four"
Child "ReadLine", "Do Until WScript.StdIn.AtEndOfStream|WScript.Echo WScript.StdIn.Line & ""["" & WScript.StdIn.ReadLine & ""]""|Loop|WScript.Echo WScript.StdIn.Line & "","" & WScript.StdIn.Column"
Child "ReadAll", "x = WScript.StdIn.ReadAll|WScript.Echo Len(x) & Replace(x, vbCrLf, ""/"") & WScript.StdIn.AtEndOfStream"
Child "Read", "x = WScript.StdIn.Read(4) & ""/"" & WScript.StdIn.Read(3) & ""/"" & WScript.StdIn.Read(100)|WScript.Echo Replace(Replace(x, vbCr, ""r""), vbLf, ""n"") & WScript.StdIn.AtEndOfStream"
Child "ReadLine, then ReadAll twice", "x = WScript.StdIn.ReadLine & WScript.StdIn.ReadAll|WScript.Echo Len(x)|x = WScript.StdIn.ReadAll|WScript.Echo ""["" & x & ""]"""
Child "SkipLine and Skip", "WScript.StdIn.SkipLine|WScript.StdIn.Skip 1|WScript.Echo WScript.StdIn.ReadLine & WScript.StdIn.AtEndOfLine & WScript.StdIn.Column"
feed = ""

WScript.Echo "=== exit codes ==="
For Each k In Array("", "WScript.Quit", "WScript.Quit 1", "WScript.Quit 255", "WScript.Quit 256", "WScript.Quit 65536", "WScript.Quit -1", "WScript.Quit 1.5", "WScript.Quit 2.5", "WScript.Quit ""7""", "WScript.Quit True", "WScript.Quit Empty", "WScript.Quit 2147483647", "WScript.Quit Null", "WScript.Quit ""x""", "x = 1 / 0", "x = ", "Err.Raise 5", "Err.Raise 1000", "On Error Resume Next|x = 1 / 0", "On Error Resume Next|x = 1 / 0|WScript.Quit Err.Number", "On Error Resume Next|WScript.Quit 9|WScript.Echo ""not here""", "Execute ""WScript.Quit 8""|WScript.Echo ""not here""", "Function F|WScript.Quit 8|End Function|x = Eval(""F"")|WScript.Echo ""not here""", "WScript.Timeout = 1|Do|Loop", "WScript.Echo ""x""|WScript.Quit 2", "On Error Resume Next|WScript.Quit 1, 2|WScript.Echo Err.Number", "WScript.Quit(3)", "Call WScript.Quit(4)", "x = WScript.Quit(5)|WScript.Echo ""not here""", "On Error Resume Next|WScript.Timeout = -1|WScript.Echo Err.Number & "" "" & WScript.Timeout", "On Error Resume Next|WScript.Timeout = ""x""|WScript.Echo Err.Number & "" "" & WScript.Timeout", "WScript.Timeout = 1.6|WScript.Echo WScript.Timeout", "WScript.Timeout = 1|WScript.Timeout = 0|WScript.Sleep 1500|WScript.Echo ""still here""", "WScript.Timeout = 1|WScript.Sleep 1500|WScript.Echo ""still here""")
    Child k, k
Next
For Each k In Array("WScript.Interactive = False|WScript.Echo ""x""|x = 1 / 0")
    Child "(on purpose) " & k, k
Next

WScript.Echo "=== where an error is reported ==="
For Each k In Array("x = 1 / 0", "  x = 1 / 0", "Dim x|x = 1 : x = 1 / 0", "x = 5 + _|  1 / 0", "If 1 / 0 Then x = 1", "If False Then|ElseIf 1 / 0 Then|End If", "If True Then x = 1 / 0 Else x = 2", "For i = 1 To 1 / 0|Next", "For i = 1 To 2 Step 1 / 0|Next", "For Each i In 5|Next", "Do While 1 / 0|Loop", "Do|x = 1|Loop Until 1 / 0", "While 1 / 0|Wend", "Select Case 1 / 0|Case 1|End Select", "Select Case 1|Case 1 / 0|End Select", "With 5|End With", _
    "Call NoSuch(1)", "NoSuch 1", "x = NoSuch(1)", "x = NoSuch", "Option Explicit|x = 1", "Option Explicit|Dim y|y = x", "Dim a|a.b = 5", "Dim a|a.b", "Set a = 5", "Set a = Nothing|a.b", "Dim a(2)|a(3) = 1", "Dim a(2)|x = 1 + a(3)", "ReDim a(-5)", "Dim a(2)|ReDim a(3)", "Const c = 1|c = 2", "Sub S(a)|End Sub|S", "Sub S(a)|End Sub|S 1, 2", "Function F|F = 1 / 0|End Function|x = 1|x = F", "Class C|Public Property Get P|P = 1 / 0|End Property|End Class|Set o = New C|x = o.P", "Class C|End Class|Set o = New C|o.zz = 1", "Class C|End Class|Set o = New C|x = 1 + o.zz", "Class C|Private Sub Class_Initialize|x = 1 / 0|End Sub|End Class|Set o = New C", "Set o = New NoSuch", "Set o = CreateObject(""No.Such"")", _
    "x = CInt(""a"")", "x = Mid(""a"", 0)", "x = Left(""abc"", -1) & ""x""", "Err.Raise 1000, ""src"", ""text""", "Sub S|On Error GoTo 0|x = 1 / 0|End Sub|On Error Resume Next|S|On Error GoTo 0|S", "x = 1|:::x = 1 / 0", "x = ""a"" : x = x * 2", "x = CreateObject(""Scripting.FileSystemObject"").GetFile(""nosuch"").Size", "Dim d|Set d = CreateObject(""Scripting.Dictionary"")|d.Add 1, 1|d.Add 1, 2", "Randomize 1, 2", "x = Array(1)(5)", "x = Split(""a"")(5)")
    Child k, k
Next
For Each k In Array("Execute ""x = 1 / 0""", "Execute ""x = 1"" & vbLf & ""  y = 1 / 0""", "Execute ""x = ""|", "x = Eval(""1 / 0"")", "x = Eval(""1 +"")", "ExecuteGlobal ""Sub S"" & vbLf & ""x = 1 / 0"" & vbLf & ""End Sub""|S")
    Child "(on purpose) " & k, k
Next
WScript.Echo "=== where a mistake in the text is reported ==="
For Each k In Array("x = ""abc", "Dim 5", "Dim a,", "If x Then|y = 1", "If x|End If", "End If", "Next", "For i = 1|Next", "For i = 1 To 2|x = 1", "Do|x = 1", "Loop", "Wend", "While x|", "Select Case x|Case 1", "Case 1", "Sub S|x = 1", "End Sub", "Sub|End Sub", "Function F(|End Function", "Function F(a b)|End Function", "Class C|x = 1|End Class", "Class C|Public Property Get P|End Class", "With x|y = 1", "Exit Do", "Exit Sub", "Exit For", "Exit Function", "x = 1 y = 2", "x == 1", "x = @", "x = 1 $ 2", "x = &HZ", "x = 1.2.3", "x = 1e", "Set x", "Set x =", "Call", "On Error Goto 5", "On Error Resume", "On Resume Next", "Option Foo", "Const c", "ReDim a", "ReDim Preserve", "Erase", "x.", "x..y", ".x = 1", "x = y z", "Private Sub S|End Function", "x = Not", "x = 5 And", "a(1 = 2", "For Each x|Next", "For Each x In|Next", "Dim If", "Class|End Class", "Sub S|Sub T|End Sub|End Sub", "If x Then y = 1 Else", "x = ""a"" ""b""", "x = [a", "x = a!b", "goto x", "x: y = 1", "rem", "x = 1 ' text", "Dim s|Sub S|End Sub", "Function F(F)|End Function", "Do While x|Loop While y", "x = New", "x = Is", "Default x", "y = 1|  x = (1", "If True Then x = ", "Sub S|  x = 1)|End Sub", "x = 1 +|y = 2", "x = ""a"" & |y = 2", "  Dim 5", "y = 1 : Dim 5", "  If x", "  For i", "y = 1|  End If", "x = ""a|y = 1", "Function F|  F = 1|End Sub", "Class C|  Public Sub S|  End Function|End Class", "If a Then|ElseIf|End If", "Select Case|End Select", "Do Until|Loop", "Set = 5", "Dim x(|", "Const c = ", "Const c = -1", "Public Default Sub S|End Sub", "Property Get P|End Property")
    Child k, k
Next
For Each k In Array("x = ", "x = (1", "x = 1)", "x = 1 +* 2", "x = #13/13/2020#", "Call 5", "x = 1|Option Explicit", "Const c = x", "S(1, 2)", "If x Then Else", "Dim a|Dim a", "  x = ", "y = 1 : x = ", "WScript.Echo ""a"", |y = 1")
    Child "(on purpose) " & k, k
Next
If fso.FileExists(file) Then fso.DeleteFile file
