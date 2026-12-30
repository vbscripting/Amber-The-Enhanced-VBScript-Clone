' difftest14.vbs

' Round 14 -- Excel and Word, as far as they are on this PC; a program that is not
' there is skipped. Everything happens in new, invisible documents that are closed
' again without saving. The rest of the test is about other objects of Windows that a
' script talks to in the same way: collections, arrays, values that come back through
' an argument, and dates.
' run_tests.abs runs this pair and compares the two; by hand it is
'   cscript //nologo difftest14.vbs > vbs14.txt
'   amber.exe difftest14.abs > abs14.txt
Option Explicit
Dim xl, wb, ws, wd, doc, a, b, i, o, r, x, n, heard, fso, sh, tmp
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
tmp = fso.GetSpecialFolder(2).Path & "\Amber_Difftest14"
If fso.FolderExists(tmp) Then fso.DeleteFolder tmp, True
fso.CreateFolder tmp

Sub S(code)
    Try code, code
End Sub
' Where Amber does something else on purpose: VBScript knows no numbers beyond a Long.
Sub OnPurpose(code)
    Try "(on purpose) " & code, code
End Sub
Sub Try(what, code)
    Dim e, t
    r = Empty
    On Error Resume Next
    Err.Clear
    ExecuteGlobal code
    e = Err.Number
    t = "?" : t = Show(r)
    On Error GoTo 0
    If e <> 0 Then
        WScript.Echo what & "  ->  error " & e
    Else
        WScript.Echo what & "  ->  " & TypeName(r) & " [" & t & "]"
    End If
End Sub
Function Show(v)
    Dim i, j, c, x, p, two
    If TypeName(v) = "Byte()" Then
        For i = 1 To LenB(v)
            p = p & Right("0" & Hex(AscB(MidB(v, i, 1))), 2) & " "
        Next
        Show = p
    ElseIf IsArray(v) Then
        two = 0
        On Error Resume Next
        two = UBound(v, 2)
        If Err.Number <> 0 Then two = "none"
        On Error GoTo 0
        p = ""
        For i = LBound(v) To UBound(v)
            If p <> "" Then p = p & "; "
            If two = "none" Then
                p = p & Show(v(i))
            Else
                For j = LBound(v, 2) To UBound(v, 2)
                    If j > LBound(v, 2) Then p = p & ", "
                    p = p & Show(v(i, j))
                Next
            End If
        Next
        Show = "{" & LBound(v) & ".." & UBound(v) & ": " & p & "}"
    ElseIf IsNull(v) Then
        Show = "Null"
    ElseIf IsObject(v) Then
        If v Is Nothing Then Show = "Nothing" Else Show = "object"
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
' The program, or Nothing. An instance of its own: what is open already is left alone.
Function Start(id)
    Set Start = Nothing
    On Error Resume Next
    Set Start = CreateObject(id)
End Function

Title "values that come back through an argument"
Dim reg, names, types, value
Set reg = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
Const HKLM = &H80000002
Const CV = "SOFTWARE\Microsoft\Windows NT\CurrentVersion"
S "r = reg.GetStringValue(HKLM, CV, ""SystemRoot"", value) & TypeName(value) & LCase(value)"
S "value = 5 : r = reg.GetStringValue(HKLM, CV, ""NoSuchValue"", value) & TypeName(value)"
S "value = ""x"" : r = reg.GetDWORDValue(HKLM, CV, ""NoSuchValue"", value) & TypeName(value)"
S "r = reg.GetDWORDValue(HKLM, ""SYSTEM\CurrentControlSet\Control\Windows"", ""ErrorMode"", value) & TypeName(value) & value"
S "r = reg.GetMultiStringValue(HKLM, ""SYSTEM\CurrentControlSet\Control\Session Manager"", ""BootExecute"", value) & TypeName(value) : r = r & LBound(value) & UBound(value)"
S "r = reg.GetBinaryValue(HKLM, CV, ""DigitalProductId"", value) & TypeName(value) & UBound(value) & TypeName(value(0))"
S "r = reg.GetExpandedStringValue(HKLM, ""SYSTEM\CurrentControlSet\Control\Session Manager\Environment"", ""windir"", value) & LCase(value)"
S "r = reg.EnumKey(HKLM, ""SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList"", names) & TypeName(names) & LBound(names) & names(0)"
S "r = reg.EnumValues(HKLM, ""SYSTEM\CurrentControlSet\Control\Windows"", names, types) & TypeName(names) & TypeName(types) & (UBound(names) = UBound(types)) & TypeName(types(0))"
S "n = 0 : For Each x In names : n = n + 1 : Next : r = (n = UBound(names) + 1)"
S "r = reg.EnumKey(HKLM, ""SOFTWARE\NoSuchKey"", names) & TypeName(names)"
S "Dim box(2) : r = reg.GetStringValue(HKLM, CV, ""SystemRoot"", box(1)) & LCase(box(1))"
S "Dim dd : Set dd = CreateObject(""Scripting.Dictionary"") : dd(""v"") = """" : reg.GetStringValue HKLM, CV, ""SystemRoot"", dd(""v"") : r = ""["" & dd(""v"") & ""]"""
S "Class Holder : Public v : End Class : Dim hh : Set hh = New Holder : reg.GetStringValue HKLM, CV, ""SystemRoot"", hh.v : r = ""["" & hh.v & ""]"""
S "Sub Fetch(ByRef into) : reg.GetStringValue HKLM, CV, ""SystemRoot"", into : End Sub : value = """" : Fetch value : r = LCase(value)"
S "Sub FetchCopy(ByVal into) : reg.GetStringValue HKLM, CV, ""SystemRoot"", into : End Sub : value = ""same"" : FetchCopy value : r = value"
S "value = ""same"" : reg.GetStringValue HKLM, CV, ""SystemRoot"", (value) : r = value"
S "Function FetchF : Dim l : reg.GetStringValue HKLM, CV, ""SystemRoot"", l : FetchF = LCase(l) : End Function : r = FetchF"

Title "WMI"
Dim wmi : Set wmi = GetObject("winmgmts:\\.\root\cimv2")
S "For Each o In wmi.ExecQuery(""Select * From Win32_OperatingSystem"") : r = TypeName(o.Caption) & TypeName(o.LastBootUpTime) & TypeName(o.NumberOfUsers) & TypeName(o.FreePhysicalMemory) & TypeName(o.MUILanguages) & TypeName(o.PAEEnabled) & TypeName(o.CSDVersion) : Next"
S "For Each o In wmi.ExecQuery(""Select * From Win32_OperatingSystem"") : r = o.MUILanguages : Next"
S "For Each o In wmi.ExecQuery(""Select * From Win32_LogicalDisk Where DeviceID = 'C:'"") : r = o.DeviceID & o.DriveType & TypeName(o.Size) & TypeName(o.FreeSpace) & (o.Size > 1000) & Int(o.Size / 1024 / 1024 / 1024) & FormatNumber(o.Size / 1048576, 0) : Next"
S "For Each o In wmi.InstancesOf(""Win32_BIOS"") : r = TypeName(o.BIOSVersion) & o.PrimaryBIOS & o.ReleaseDate & o.Properties_(""Name"").Value : Next"
S "Set o = wmi.Get(""Win32_Service.Name='EventLog'"") : r = o.Name & o.State & o.Started & o.StartMode & TypeName(o.InterrogateService)"
S "Set o = wmi.ExecQuery(""Select * From Win32_Service Where Name = 'NoSuchService'"") : r = o.Count"
S "Set o = wmi.ExecQuery(""Select * From NoSuchClass"") : r = o.Count"
S "r = """" : For Each o In wmi.ExecQuery(""Select Name From Win32_ComputerSystem"") : For Each x In o.Properties_ : r = r & x.Name & ""="" & TypeName(x.Value) & "" "" : Next : Next"
S "For Each o In wmi.ExecQuery(""Select * From Win32_Process Where Name = 'explorer.exe'"") : x = """" : n = 5 : r = o.GetOwner(x, n) & (LCase(x) = LCase(sh.ExpandEnvironmentStrings(""%USERNAME%""))) & TypeName(n) : Next"
S "Set x = reg.Methods_(""GetStringValue"").InParameters.SpawnInstance_ : x.hDefKey = HKLM : x.sSubKeyName = CV : x.sValueName = ""SystemRoot"" : Set o = reg.ExecMethod_(""GetStringValue"", x) : r = o.ReturnValue & LCase(o.sValue)"
S "Set o = GetObject(""winmgmts:\\.\root\cimv2:Win32_LogicalDisk.DeviceID='C:'"") : r = o.Path_.RelPath & o.VolumeDirty"
S "Set o = CreateObject(""WbemScripting.SWbemLocator"").ConnectServer(""."", ""root\cimv2"") : r = TypeName(o) & o.Security_.ImpersonationLevel"
S "Set o = CreateObject(""WbemScripting.SWbemDateTime"") : o.Value = ""20200304130506.000000+060"" : r = o.GetVarDate(False) & ""|"" & o.Year & o.UTC & ""|"" & TypeName(o.GetVarDate)"

S "Set o = wmi.ExecNotificationQuery(""Select * From __InstanceCreationEvent Within 1 Where TargetInstance ISA 'Win32_Process' And TargetInstance.Name = 'nosuch.exe'"") : Set x = o.NextEvent(300)"
S "Set o = GetObject(""WinNT://"" & sh.ExpandEnvironmentStrings(""%COMPUTERNAME%"")) : o.Filter = Array(""user"") : n = 0 : For Each x In o : n = n + 1 : r = x.Class & TypeName(x.Name) & x.Parent : Next : r = LCase(r) & n"

Title "ADO and arrays"
Dim rs, cn, st
Set rs = CreateObject("ADODB.Recordset")
S "rs.Fields.Append ""name"", 200, 30 : rs.Fields.Append ""n"", 3 : rs.Fields.Append ""d"", 7 : rs.Fields.Append ""c"", 6 : rs.Fields.Append ""b"", 11 : rs.Fields.Append ""big"", 20 : rs.Fields.Append ""x"", 5 : rs.CursorLocation = 3 : rs.Open"
S "For i = 1 To 5 : rs.AddNew : rs(""name"") = ""row "" & i : rs(""n"") = 10 - i : rs(""d"") = DateSerial(2020, i, 1) : rs(""c"") = i * 1.25 : rs(""b"") = (i > 2) : rs(""big"") = 3000000000 * i : rs(""x"") = i / 4 : rs.Update : Next : r = rs.RecordCount"
S "rs.Sort = ""n ASC"" : r = """" : Do Until rs.EOF : r = r & rs(""name"") & "","" & rs(1) & "","" & rs.Fields(""d"").Value & "","" & rs!c & ""; "" : rs.MoveNext : Loop"
S "rs.MoveFirst : r = """" : Do Until rs.EOF : r = r & rs(""name"") & "","" & rs(1) & "","" & rs.Fields(""d"").Value & "","" & rs(""c"") & ""; "" : rs.MoveNext : Loop"
OnPurpose "rs.MoveFirst : r = rs.GetRows(2)"
S "rs.MoveFirst : r = rs.GetRows(3, , Array(""name"", ""c""))"
S "rs.MoveFirst : r = rs.GetRows(, , ""n"")"
S "rs.MoveFirst : r = rs.GetString(2, 2, "","", "";"", ""-"")"
S "rs.Filter = ""n > 6 AND b = False"" : r = rs.RecordCount : rs.Filter = 0 : r = r & rs.RecordCount"
S "rs.MoveFirst : rs.Find ""name = 'row 3'"" : r = rs(""n"") & rs.AbsolutePosition"
OnPurpose "r = """" : For Each x In rs.Fields : r = r & x.Name & x.Type & x.DefinedSize & TypeName(x.Value) & "" "" : Next"
OnPurpose "rs.MoveFirst : r = TypeName(rs(""big"").Value) & rs(""big"") & TypeName(rs(""big"") * 1) & (rs(""big"") + 1)"
S "rs.MoveFirst : rs(""n"") = Null : rs.Update : r = TypeName(rs(""n"").Value) & (rs(""n"") & ""x"") & IsNull(rs(""n""))"
S "rs.MoveFirst : rs(""n"") = ""abc"""
S "rs.CancelUpdate : rs.MoveLast : rs.Delete : rs.MoveFirst : r = rs.RecordCount & rs.Supports(16777216)"
S "r = rs(""nosuch"")"
S "rs.Close : r = rs.State"
S "Set cn = CreateObject(""ADODB.Connection"") : r = cn.State & cn.CommandTimeout & TypeName(cn.Properties) : Set o = CreateObject(""ADODB.Command"") : Set o.ActiveConnection = cn"
S "Set o = CreateObject(""ADODB.Command"") : o.ActiveConnection = cn"
S "Set o = CreateObject(""ADODB.Command"") : o.CommandText = ""x"" : o.Parameters.Append o.CreateParameter(""p"", 200, 1, 10, ""v"") : r = o.Parameters.Count & o.Parameters(0).Value & o.Parameters(""p"").Name : o.Parameters(0) = ""w"" : r = r & o.Parameters(""p"")"
S "Set cn = CreateObject(""ADODB.Connection"") : cn.Open ""Provider=Microsoft.ACE.OLEDB.99.0;Data Source=c:\nosuch.accdb"""
S "Set st = CreateObject(""ADODB.Stream"") : st.Type = 2 : st.Charset = ""utf-8"" : st.Open : st.WriteText ""caf"" & ChrW(233) & ChrW(8364) & vbCrLf & ""two"" : r = st.Size & ""|"" & st.Position : st.Position = 0 : r = r & st.ReadText(-2) & ""|"" & st.ReadText"
S "st.Position = 0 : st.Type = 1 : x = st.Read : r = TypeName(x) & LenB(x) & UBound(x) & AscB(MidB(x, 4, 1)) & VarType(x)"
S "Set b = CreateObject(""ADODB.Stream"") : b.Type = 1 : b.Open : b.Write x : b.Position = 3 : r = b.Read(2) : b.Close"
S "Set b = CreateObject(""ADODB.Stream"") : b.Type = 1 : b.Open : b.Write ""text"""
S "st.SaveToFile tmp & ""\s.txt"", 2 : r = fso.GetFile(tmp & ""\s.txt"").Size : st.Close : Set st = CreateObject(""ADODB.Stream"") : st.Open : st.Charset = ""utf-8"" : st.LoadFromFile tmp & ""\s.txt"" : r = r & st.ReadText"
S "Set rs = CreateObject(""ADODB.Recordset"") : rs.Fields.Append ""n"", 3 : rs.Open : rs.AddNew ""n"", 5 : Set b = CreateObject(""ADODB.Stream"") : rs.Save b, 1 : r = TypeName(b) & (b.Size > 100) : rs.Close : b.Position = 0 : rs.Open b : r = r & rs(""n"")"

Title "XML and the web"
Dim xd
Set xd = CreateObject("MSXML2.DOMDocument.6.0") : xd.async = False
S "r = xd.loadXML(""<list a='1'><item id='x'>one</item><item id='y'>two</item><item/></list>"") & xd.documentElement.childNodes.length"
S "r = """" : For Each o In xd.selectNodes(""//item"") : r = r & o.text & o.getAttribute(""id"") & TypeName(o.getAttribute(""nosuch"")) & "" "" : Next"
S "r = xd.selectSingleNode(""//item[@id='y']"").text & (xd.selectSingleNode(""//nosuch"") Is Nothing) & TypeName(xd.selectSingleNode(""//nosuch""))"
S "r = xd.selectSingleNode(""//nosuch"").text"
S "Set o = xd.createElement(""new"") : o.setAttribute ""n"", 5 : o.text = ""<&>"" : xd.documentElement.appendChild o : r = xd.documentElement.lastChild.xml"
S "r = xd.documentElement.childNodes(0).text & xd.documentElement.childNodes.item(1).text & xd.documentElement.attributes.getNamedItem(""a"").value"
S "r = xd.loadXML(""<a><b></a>"") & xd.parseError.errorCode & xd.parseError.line"
S "xd.loadXML ""<a>caf"" & ChrW(233) & ""</a>"" : xd.save tmp & ""\x.xml"" : Set o = CreateObject(""MSXML2.DOMDocument.6.0"") : o.async = False : r = o.load(tmp & ""\x.xml"") & o.documentElement.text & fso.GetFile(tmp & ""\x.xml"").Size"
S "Set o = CreateObject(""MSXML2.DOMDocument.6.0"") : o.loadXML ""<x:stylesheet version='1.0' xmlns:x='http://www.w3.org/1999/XSL/Transform'><x:output method='text'/><x:template match='/'>[<x:value-of select='a'/>]</x:template></x:stylesheet>"" : r = xd.transformNode(o)"
S "Set o = xd.createElement(""b"") : o.dataType = ""bin.base64"" : o.text = ""YWJj"" : x = o.nodeTypedValue : r = TypeName(x) & LenB(x) & Chr(AscB(MidB(x, 2, 1))) : o.nodeTypedValue = x : r = r & o.text"
S "Set o = CreateObject(""WinHttp.WinHttpRequest.5.1"") : r = TypeName(o) : o.Send"
S "Set o = CreateObject(""MSXML2.XMLHTTP.6.0"") : r = o.readyState : r = r & o.status"

' the network: one small page, asked for in three ways
S "Set o = CreateObject(""MSXML2.XMLHTTP.6.0"") : o.open ""GET"", ""http://example.com/"", False : o.send : r = o.status & TypeName(o.responseBody) & (LenB(o.responseBody) > 100) & (Len(o.responseText) > 100) & o.getResponseHeader(""Content-Type"")"
S "Set o = CreateObject(""WinHttp.WinHttpRequest.5.1"") : o.Open ""GET"", ""http://example.com/"", False : o.Send : r = o.Status & o.StatusText & TypeName(o.ResponseBody)"
Dim web, ended : ended = False
Sub Ready
    If web.readyState = 4 Then ended = True
End Sub
S "Set web = CreateObject(""MSXML2.XMLHTTP.6.0"") : web.onreadystatechange = GetRef(""Ready"") : web.open ""GET"", ""http://example.com/"", True : web.send"
For i = 1 To 200
    If Not ended Then WScript.Sleep 50
Next
S "r = ended & web.status"

Title "the shell and .NET"
S "Set o = CreateObject(""Shell.Application"").NameSpace(""C:\Windows"") : r = o.Title & TypeName(o.Self) & o.Self.Path & TypeName(o.ParseName(""explorer.exe"")) & o.ParseName(""explorer.exe"").Name"
S "Set o = CreateObject(""Shell.Application"").NameSpace(""C:\nosuch"") : r = TypeName(o)"
' the usual way to make a zip file
fso.CreateTextFile(tmp & "\t.zip").Write "PK" & Chr(5) & Chr(6) & String(18, Chr(0))
fso.CreateTextFile(tmp & "\in.txt").Write "some text"
S "Set o = CreateObject(""Shell.Application"").NameSpace(tmp & ""\t.zip"") : r = TypeName(o) & o.Items.Count : o.CopyHere tmp & ""\in.txt"""
Sub WaitForItems
    Dim i
    On Error Resume Next
    For i = 1 To 100
        If o.Items.Count = 0 And Err.Number = 0 Then WScript.Sleep 100
        If Err.Number <> 0 Then Exit Sub
    Next
End Sub
WaitForItems
S "r = o.Items.Count & o.Items.Item(0).Name & (fso.GetFile(tmp & ""\t.zip"").Size > 100)"
S "n = 0 : For Each x In CreateObject(""Shell.Application"").NameSpace(""C:\Windows"").Items : n = n + 1 : Next : r = (n > 10)"
S "Set o = CreateObject(""System.Collections.ArrayList"") : o.Add ""pear"" : o.Add ""apple"" : o.Add 5 : r = o.Count & o.Contains(""apple"") & o(0) & o.Item(2) & TypeName(o(2)) : o.RemoveAt 2 : o.Sort : r = r & Join(o.ToArray, "","")"
S "Set o = CreateObject(""System.Collections.ArrayList"") : o.Add 3 : o.Add 1 : o.Add 2 : o.Sort : o.Reverse : r = """" : For Each x In o : r = r & x : Next : r = r & o.IndexOf(1, 0) & UBound(o.ToArray)"
S "Set o = CreateObject(""System.Collections.Hashtable"") : o.Add ""k"", 5 : o.Add ""l"", ""v"" : r = o.Count & o(""k"") & o.ContainsKey(""l"")"
S "Set o = CreateObject(""System.Text.UTF8Encoding"") : x = o.GetBytes_4(""caf"" & ChrW(233)) : r = TypeName(x) & LenB(x) & UBound(x) & o.GetString((x))"
S "Set o = CreateObject(""System.Security.Cryptography.MD5CryptoServiceProvider"") : b = o.ComputeHash_2((CreateObject(""System.Text.UTF8Encoding"").GetBytes_4(""abc""))) : r = """" : For i = 1 To LenB(b) : r = r & LCase(Right(""0"" & Hex(AscB(MidB(b, i, 1))), 2)) : Next"
S "Set o = CreateObject(""System.Random"") : x = o.Next_3(1, 10) : r = TypeName(x) & (x >= 1 And x < 10)"
S "Set o = CreateObject(""System.Collections.Queue"") : o.Enqueue 1 : o.Enqueue ""b"" : r = o.Dequeue & o.Dequeue & o.Count"
S "Set o = CreateObject(""System.Text.StringBuilder"") : o.Append_3 ""a"" : o.AppendFormat ""{0}-{1}"", ""x"", 5 : r = o.ToString & o.Length"
S "Set o = CreateObject(""Schedule.Service"") : o.Connect : r = TypeName(o.GetFolder(""\"")) & o.GetFolder(""\"").Path & o.Connected"
S "Set o = CreateObject(""SAPI.SpVoice"") : r = TypeName(o) & (o.GetVoices.Count > 0) & o.Rate"
S "Set o = CreateObject(""HNetCfg.FwPolicy2"") : r = TypeName(o.CurrentProfileTypes) & TypeName(o.Rules)"
S "Set o = CreateObject(""WScript"" & "".Network"") : r = (o.ComputerName = sh.ExpandEnvironmentStrings(""%COMPUTERNAME%"")) & (o.UserName = sh.ExpandEnvironmentStrings(""%USERNAME%"")) & TypeName(o.EnumNetworkDrives)"

Title "Excel"
Set xl = Start("Excel.Application")
If xl Is Nothing Then
    WScript.Echo "not on this PC"
Else
    xl.Visible = False : xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Add : Set ws = wb.Worksheets(1)
    S "r = TypeName(xl) & TypeName(wb) & TypeName(ws) & TypeName(ws.Range(""A1"")) & TypeName(xl.Workbooks) & TypeName(ws.Cells)"
    S "ws.Range(""A1"").Value = 5 : r = ws.Range(""A1"").Value"
    S "ws.Cells(2, 1) = ""text"" : ws.Cells(3, 1).Value = 1.5 : ws.Cells(4, 1) = DateSerial(2020, 3, 4) : ws.Cells(5, 1) = True : ws.Cells(6, 1) = CCur(2.5) : r = ws.Cells(2, 1)"
    S "a = ws.Range(""A1:B6"").Value : r = a"
    S "r = LBound(a) & UBound(a) & LBound(a, 2) & UBound(a, 2) & a(1, 1) & TypeName(a(4, 1)) & TypeName(a(6, 1)) & TypeName(a(1, 2))"
    S "r = a(0, 0)"
    S "a = ws.Range(""A1:B6"").Value2 : r = TypeName(a(4, 1)) & TypeName(a(6, 1))"
    S "a(1, 1) = ""changed"" : ws.Range(""C1:D6"").Value = a : r = ws.Range(""C1"").Value & ws.Range(""C3"").Value & TypeName(ws.Range(""D1"").Value)"
    S "ReDim b(2, 1) : b(0, 0) = ""x"" : b(2, 1) = 7 : ws.Range(""F1:G3"").Value = b : r = ws.Range(""F1:G3"").Value"
    S "ws.Range(""F5:H5"").Value = Array(1, ""two"", 3.5) : r = ws.Range(""F5:H5"").Value"
    S "r = ws.Range(""A1"").Resize(1, 1).Value"
    S "n = 0 : For Each x In ws.Range(""F1:G3"") : n = n + 1 : Next : r = n"
    S "n = """" : For Each x In ws.Range(""F5:H5"").Cells : n = n & x.Address & x.Value & "" "" : Next : r = n"
    S "n = 0 : For Each x In a : n = n + 1 : Next : r = n"
    S "ws.Range(""J1"").Formula = ""=SUM(1,2)"" : r = ws.Range(""J1"").Value & ws.Range(""J1"").Formula & ws.Range(""J1"").Text"
    S "ws.Range(""J2"").Formula = ""=1/0"" : r = TypeName(ws.Range(""J2"").Value) & IsError(ws.Range(""J2"").Value)"
    S "ws.Range(""J2"").Formula = ""=1/0"" : r = TypeName(ws.Range(""J2"").Value) & VarType(ws.Range(""J2"").Value) & ws.Range(""J2"").Text"
    S "r = xl.WorksheetFunction.Max(3, 9, 4) & xl.WorksheetFunction.Sum(ws.Range(""F5"").Value, 2)"
    S "r = xl.WorksheetFunction.VLookup(""nosuch"", ws.Range(""A1:B6""), 2, False)"
    S "ws.Name = ""Data"" : r = wb.Worksheets(""Data"").Name & wb.Sheets.Count & ws.Index"
    S "ws.Range(""A1"").Font.Bold = True : ws.Range(""A1"").Interior.Color = RGB(255, 0, 0) : r = ws.Range(""A1"").Font.Bold & ws.Range(""A1"").Interior.Color"
    S "r = ws.Cells(ws.Rows.Count, 1).End(-4162).Row & ws.UsedRange.Address"
    S "r = ws.Range(""NoSuchName"").Value"
    S "r = wb.Worksheets(""nosuch"").Name"
    S "r = wb.Worksheets(99).Name"
    S "ws.NoSuchThing = 5"
    S "ws.Range(""A1"", ""A3"").Sort ws.Range(""A1""), 1 : r = ws.Range(""A1:A3"").Value"
    S "Set o = ws.Range(""A1:A6"").Find(""text"") : r = o.Address : Set o = ws.Range(""A1:A6"").Find(""nosuch"") : r = r & TypeName(o)"
    S "xl.Range(""Data!B1"").Value = ""b"" : r = xl.Evaluate(""1+2"") & xl.ActiveSheet.Range(""B1"")"
    S "r = xl.International(5) & TypeName(xl.Version) & xl.Name"
    S "With ws.PageSetup : .Orientation = 2 : r = .Orientation : End With"
    S "ws.Range(""L1"").NumberFormat = ""0.00"" : ws.Range(""L1"") = 2 / 3 : r = ws.Range(""L1"").Text & ws.Range(""L1"").Value"
    S "ws.Range(""M1:M3"").Value = xl.WorksheetFunction.Transpose(Array(1, 2, 3)) : r = ws.Range(""M1:M3"").Value"
    S "ws.Range(""N1"").Value = Null : r = TypeName(ws.Range(""N1"").Value)"
    S "ws.Range(""N1"").Value = Empty : r = TypeName(ws.Range(""N1"").Value) : ws.Range(""N1"").Value = CLng(70000) : r = r & TypeName(ws.Range(""N1"").Value)"
    S "ws.Range(""N1"").Value = 3000000000 : r = TypeName(ws.Range(""N1"").Value) & ws.Range(""N1"").Value"
    S "wb.SaveAs tmp & ""\t.xlsx"" : r = wb.Name & wb.Saved & fso.FileExists(tmp & ""\t.xlsx"") : wb.SaveAs tmp & ""\t.csv"", 6 : r = r & wb.Name & wb.FileFormat"
    S "wb.Close False : r = xl.Workbooks.Count"
    S "Set wb = xl.Workbooks.Open(tmp & ""\t.xlsx"") : r = wb.Worksheets(1).Name & wb.Worksheets(1).Range(""F5"").Value & wb.ReadOnly : wb.Close False"
    S "Set wb = GetObject(tmp & ""\t.xlsx"") : r = TypeName(wb) & wb.Name : wb.Close False"
    heard = ""
    S "Set wb = Nothing : Set ws = Nothing : xl.Quit : Set xl = Nothing : r = 1"
    ' events: an Excel of its own that reports what happens in it
    On Error Resume Next
    Set xl = WScript.CreateObject("Excel.Application", "xl_")
    On Error GoTo 0
    xl.DisplayAlerts = False
    S "Set wb = xl.Workbooks.Add : heard = """" : wb.Worksheets(1).Range(""B2"").Value = 1 : r = heard"
    S "heard = """" : wb.Worksheets(1).Range(""A1:B2"").Value = 1 : r = heard"
    S "heard = """" : wb.Worksheets.Add : r = heard"
    S "heard = """" : wb.Close False : r = heard"
    S "WScript.DisconnectObject xl : heard = """" : Set wb = xl.Workbooks.Add : wb.Close False : r = heard"
    S "Set wb = Nothing : xl.Quit : Set xl = Nothing : r = 1"
End If
Sub xl_NewWorkbook(book)
    heard = heard & "NewWorkbook " & TypeName(book) & "; "
End Sub
Sub xl_SheetChange(sheet, target)
    heard = heard & "SheetChange " & TypeName(sheet) & " " & target.Address & "; "
End Sub
Sub xl_WorkbookNewSheet(book, sheet)
    heard = heard & "WorkbookNewSheet " & TypeName(sheet) & "; "
End Sub
Sub xl_WorkbookBeforeClose(book, cancel)
    heard = heard & "WorkbookBeforeClose " & TypeName(cancel) & "; "
End Sub

Title "Word"
Set wd = Start("Word.Application")
If wd Is Nothing Then
    WScript.Echo "not on this PC"
Else
    wd.Visible = False : wd.DisplayAlerts = 0
    Set doc = wd.Documents.Add
    S "r = TypeName(wd) & TypeName(doc) & TypeName(doc.Paragraphs) & wd.Documents.Count"
    S "doc.Content.Text = ""one two"" & vbCr & ""three caf"" & ChrW(233) : r = doc.Content.Text"
    S "r = doc.Paragraphs.Count & doc.Words.Count & doc.Paragraphs(1).Range.Text"
    S "n = """" : For Each x In doc.Paragraphs : n = n & Len(x.Range.Text) & "" "" : Next : r = n"
    S "With doc.Content.Find : .Text = ""two"" : .Replacement.Text = ""TWO"" : r = .Execute(, , , , , , , , , , 2) : End With : r = r & doc.Paragraphs(1).Range.Text"
    S "doc.Paragraphs(1).Range.Font.Size = 20 : doc.Paragraphs(1).Range.Font.Bold = True : r = doc.Paragraphs(1).Range.Font.Size & doc.Paragraphs(1).Range.Font.Bold"
    S "doc.Tables.Add doc.Paragraphs(2).Range, 2, 3 : doc.Tables(1).Cell(1, 2).Range.Text = ""cell"" : r = doc.Tables.Count & doc.Tables(1).Rows.Count & doc.Tables(1).Cell(1, 2).Range.Text"
    S "wd.Selection.EndKey 6 : wd.Selection.TypeText ""end"" : r = Right(doc.Content.Text, 5)"
    S "r = doc.BuiltInDocumentProperties(""Title"").Value & TypeName(doc.BuiltInDocumentProperties(""Title""))"
    S "doc.BuiltInDocumentProperties(""Title"") = ""T"" : r = doc.BuiltInDocumentProperties(""Title"")"
    S "doc.SaveAs tmp & ""\t.docx"" : r = doc.Name & doc.Saved & fso.FileExists(tmp & ""\t.docx"") : doc.SaveAs tmp & ""\t.txt"", 2 : r = r & doc.Name"
    S "doc.Variables.Add ""v"", ""x"" : r = doc.Variables(""v"").Value & doc.Variables.Count"
    S "r = doc.Bookmarks(""nosuch"").Name"
    S "doc.Close False : r = wd.Documents.Count"
    S "Set doc = Nothing : wd.Quit : Set wd = Nothing : r = 1"
End If

' the folder goes, as soon as nobody holds on to it any more
Set o = Nothing : Set x = Nothing : Set st = Nothing : Set b = Nothing
On Error Resume Next
For i = 1 To 50
    If fso.FolderExists(tmp) Then fso.DeleteFolder tmp, True : If fso.FolderExists(tmp) Then WScript.Sleep 200
Next
On Error GoTo 0
WScript.Echo "cleaned up: " & CStr(Not fso.FolderExists(tmp))
