' difftest13.vbs

' Round 13 -- events: objects that call the script. WScript.CreateObject with a prefix,
' ConnectObject and DisconnectObject; events that arrive while the script sleeps.
' (What Amber does beyond that -- a handler can answer through its ByRef arguments, and
' ConnectObject takes a recordset as well -- is in selftest_windows.abs.)
' run_tests.abs runs this pair and compares the two; by hand it is
'   cscript //nologo difftest13.vbs > vbs13.txt
'   amber.exe difftest13.abs > abs13.txt
Option Explicit
Dim rs, two, wmi, sink, i, done, n, fso, sh, re, file, head
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
Set re = New RegExp : re.Pattern = "\((\d+), (\d+)\)"
file = fso.GetSpecialFolder(2).Path & "\child13." & fso.GetExtensionName(WScript.ScriptName)
done = False

Sub Did(what, code)
    Dim e
    On Error Resume Next
    Err.Clear
    ExecuteGlobal code
    e = Err.Number
    On Error GoTo 0
    WScript.Echo what & "  ->  error " & e
End Sub

' ---- a recordset in memory
Sub rs_WillMove(reason, status, r)
    WScript.Echo "    WillMove " & reason & " " & status & " " & TypeName(reason) & TypeName(status) & TypeName(r)
End Sub
Sub rs_MoveComplete(reason, problem, status, r)
    WScript.Echo "    MoveComplete " & reason & " " & status & " " & TypeName(problem) & " " & r.BOF & r.EOF
End Sub
Sub rs_WillChangeField(count, fields, status, r)
    WScript.Echo "    WillChangeField " & count & " " & TypeName(fields) & " " & status
End Sub
Sub rs_FieldChangeComplete(count, fields, problem, status, r)
    WScript.Echo "    FieldChangeComplete " & count & " " & status
End Sub
Sub rs_WillChangeRecord(reason, count, status, r)
    WScript.Echo "    WillChangeRecord " & reason & " " & count & " " & status
End Sub
Sub rs_RecordChangeComplete(reason, count, problem, status, r)
    WScript.Echo "    RecordChangeComplete " & reason & " " & count & " " & status
End Sub
Sub rs_EndOfRecordset(more, status, r)
    WScript.Echo "    EndOfRecordset " & more & " " & status
End Sub
Did "create with a prefix", "Set rs = WScript.CreateObject(""ADODB.Recordset"", ""rs_"")"
Did "append and open", "rs.Fields.Append ""n"", 3 : rs.Fields.Append ""t"", 200, 20 : rs.Open"
Did "add 1", "rs.AddNew : rs(""n"") = 1 : rs(""t"") = ""one"" : rs.Update"
Did "add 2", "rs.AddNew Array(""n"", ""t""), Array(2, ""two"")"
Did "first", "rs.MoveFirst"
Did "next", "rs.MoveNext"
Did "past the end", "rs.MoveNext"
Did "first again", "rs.MoveFirst"
Did "where it is", "WScript.Echo ""    "" & rs(""n"")"
Did "disconnect", "WScript.DisconnectObject rs"
Did "a move nobody hears", "rs.MoveNext"

' ---- the same for an object that exists already
Sub two_onreadystatechange
    n = n + 1
End Sub
Sub two_ondataavailable
    n = n + 100
End Sub
Did "connect", "Set two = CreateObject(""MSXML2.DOMDocument.6.0"") : two.async = False : WScript.ConnectObject two, ""two_"""
Did "load", "n = 0 : two.loadXML ""<a><b/></a>"" : WScript.Echo ""    "" & two.readyState & "" "" & n"
Did "load again", "n = 0 : two.loadXML ""<a><b/></a>"" : WScript.Echo ""    "" & two.readyState & "" "" & n"
Did "load nonsense", "n = 0 : two.loadXML ""<a><b></a>"" : WScript.Echo ""    "" & two.readyState & "" "" & n"
Did "disconnect twice", "WScript.DisconnectObject two : WScript.DisconnectObject two"
Did "no longer heard", "n = 0 : two.loadXML ""<a/>"" : WScript.Echo ""    "" & n"
Did "created with a prefix", "Set two = WScript.CreateObject(""MSXML2.DOMDocument.6.0"", ""two_"") : n = 0 : two.async = False : two.loadXML ""<a/>"" : WScript.Echo ""    "" & two.readyState & "" "" & n"
Did "let go", "Set two = Nothing"

' ---- what cannot be connected
Did "a Dictionary has no events", "Set i = WScript.CreateObject(""Scripting.Dictionary"", ""x_"") : WScript.Echo TypeName(i)"
Did "ConnectObject on it", "WScript.ConnectObject CreateObject(""Scripting.Dictionary""), ""x_"""
Did "ConnectObject on Nothing", "WScript.ConnectObject Nothing, ""x_"""
Did "ConnectObject on a number", "WScript.ConnectObject 5, ""x_"""
Did "an empty prefix", "Set i = WScript.CreateObject(""ADODB.Recordset"", """") : WScript.Echo TypeName(i)"
Did "WScript.CreateObject without", "Set i = WScript.CreateObject(""ADODB.Stream"") : WScript.Echo TypeName(i)"

' ---- events that arrive while the script waits
Dim ready : ready = 0
Sub sink_OnObjectReady(o, context)
    ready = ready + 1
    WScript.Echo "    OnObjectReady " & TypeName(o) & " " & o.Path_.Class & " " & TypeName(context)
End Sub
Sub sink_OnCompleted(result, problem, context)
    WScript.Echo "    OnCompleted " & result & " " & TypeName(problem) & " " & TypeName(context)
    done = True
End Sub
Did "a WMI sink", "Set sink = WScript.CreateObject(""WbemScripting.SWbemSink"", ""sink_"") : Set wmi = GetObject(""winmgmts:\\.\root\cimv2"") : wmi.ExecQueryAsync sink, ""Select Caption From Win32_OperatingSystem"""
For i = 1 To 200
    If Not done Then WScript.Sleep 50
Next
WScript.Echo "done " & done & ", " & ready & " object(s)"

' ---- whole scripts: handlers that do not fit, fail, or end the script
' Runs a script; shows what it prints, where an error is, and how it ends. After an
' error it ends with "error": cscript gives exit code 0 then, and Amber 1.
Sub Child(title, code)
    Dim t, e, all, l, m, out, at
    Set t = fso.CreateTextFile(file, True)
    t.Write Replace(code, "|", vbCrLf)
    t.Close
    Set e = sh.Exec("cmd /s /c """ & Command() & " """ & file & """ 2>&1""")
    e.StdIn.Close
    all = "" : If Not e.StdOut.AtEndOfStream Then all = e.StdOut.ReadAll
    Do While e.Status = 0
        WScript.Sleep 5
    Loop
    out = "" : at = ""
    For Each l In Split(all, vbCrLf)
        If Left(l, 8) = "Script:" & vbTab Then
        ElseIf InStr(1, l, "child13.", 1) > 0 Then
            Set m = re.Execute(l)
            If m.Count > 0 Then out = out & " (error at " & m(0).SubMatches(0) & "," & m(0).SubMatches(1) & ")"
        ElseIf Left(l, 6) = "Line:" & vbTab Then
            out = out & " (error at " & Mid(l, 7)
        ElseIf Left(l, 6) = "Char:" & vbTab Then
            out = out & "," & Mid(l, 7) & ")"
        ElseIf Left(l, 7) <> "Error:" & vbTab And Left(l, 6) <> "Code:" & vbTab And Left(l, 8) <> "Source:" & vbTab And l <> "" Then
            out = out & " " & l
        End If
    Next
    at = CStr(e.ExitCode)
    If InStr(out, " (error at ") > 0 Then at = "error"
    WScript.Echo title & "  ->  " & at & ":" & out
End Sub
Function Command
    Command = "cscript.exe //nologo"
End Function


head = "Dim rs|Set rs = WScript.CreateObject(""ADODB.Recordset"", ""rs_"")|rs.Fields.Append ""n"", 3|rs.Open|rs.AddNew ""n"", 1|WScript.Echo ""start""|"
Child "a handler without the arguments", head & "rs.MoveFirst|WScript.Echo ""after""|Sub rs_MoveComplete|WScript.Echo ""heard""|End Sub"
Child "a handler with too few", head & "rs.MoveFirst|WScript.Echo ""after""|Sub rs_MoveComplete(a, b)|WScript.Echo ""heard"" & a|End Sub"
Child "a handler with too many", head & "rs.MoveFirst|WScript.Echo ""after""|Sub rs_MoveComplete(a, b, c, d, e, f)|WScript.Echo ""heard"" & TypeName(f)|End Sub"
Child "a Function as handler", head & "rs.MoveFirst|WScript.Echo ""after""|Function RS_movecomplete(a, b, c, d)|WScript.Echo ""heard""|rs_MoveComplete = 5|End Function"
Child "ByVal arguments", head & "rs.MoveFirst|WScript.Echo ""after""|Sub rs_WillMove(ByVal a, ByVal b, ByVal c)|WScript.Echo ""heard "" & b|b = 4|End Sub"
Child "a handler that uses the object itself", head & "rs.AddNew ""n"", 2|rs.MoveFirst|WScript.Echo ""after "" & rs(""n"")|Sub rs_MoveComplete(a, b, c, d)|WScript.Echo ""heard "" & d(""n"") & rs(""n"") & (d Is rs)|End Sub"
Child "Sleep in a handler", head & "rs.MoveFirst|WScript.Echo ""after""|Sub rs_MoveComplete(a, b, c, d)|WScript.Sleep 20|WScript.Echo ""heard""|End Sub"
Child "Option Explicit and a handler", "Option Explicit|" & head & "rs.MoveFirst|WScript.Echo ""after""|Sub rs_MoveComplete(a, b, c, d)|WScript.Echo ""heard""|nosuch = 1|WScript.Echo ""not here""|End Sub"
Child "a handler in a class does not count", head & "Class C|Public Sub rs_MoveComplete(a, b, c, d)|WScript.Echo ""heard""|End Sub|End Class|Set o = New C|rs.MoveFirst|WScript.Echo ""after"""
Child "the object at the end of the script", "Dim rs|Set rs = WScript.CreateObject(""ADODB.Recordset"", ""rs_"")|rs.Fields.Append ""n"", 3|rs.Open|WScript.Echo ""last""|Sub rs_WillMove(a, b, c)|WScript.Echo ""heard""|End Sub"
Child "a handler that comes later", head & "rs.MoveFirst|ExecuteGlobal ""Sub rs_MoveComplete(a, b, c, d) : WScript.Echo """"heard"""" : End Sub""|WScript.Echo ""now""|rs.MoveFirst|WScript.Echo ""after"""
Child "a variable instead of a handler", head & "Dim rs_MoveComplete|rs_MoveComplete = 5|rs.MoveFirst|WScript.Echo ""after "" & rs_MoveComplete"
Child "GetRef as handler", head & "Dim rs_MoveComplete|Set rs_MoveComplete = GetRef(""Heard"")|rs.MoveFirst|WScript.Echo ""after""|Sub Heard(a, b, c, d)|WScript.Echo ""heard""|End Sub"
Child "an error in a handler", head & "rs.MoveFirst|WScript.Echo ""after""|Sub rs_MoveComplete(a, b, c, d)|WScript.Echo ""heard""|x = 1 / 0|WScript.Echo ""not here""|End Sub"
Child "an error in a handler, Resume Next outside", head & "On Error Resume Next|rs.MoveFirst|WScript.Echo ""after "" & Err.Number|Sub rs_MoveComplete(a, b, c, d)|WScript.Echo ""heard""|x = 1 / 0|WScript.Echo ""not here""|End Sub"
Child "an error in a handler, Resume Next inside", head & "rs.MoveFirst|WScript.Echo ""after "" & Err.Number|Sub rs_MoveComplete(a, b, c, d)|On Error Resume Next|x = 1 / 0|WScript.Echo ""heard "" & Err.Number|End Sub"
Child "Quit in a handler", head & "rs.MoveFirst|WScript.Echo ""not here""|Sub rs_MoveComplete(a, b, c, d)|WScript.Echo ""heard""|WScript.Quit 9|End Sub"
Child "Nothing and events", head & "Dim s|Set s = rs|Set rs = Nothing|s.MoveFirst|WScript.Echo ""after""|Sub rs_MoveComplete(a, b, c, d)|WScript.Echo ""heard "" & TypeName(d)|End Sub"
If fso.FileExists(file) Then fso.DeleteFile file
