' difftest9.vbs

' Round 9 -- the COM objects that scripts use most, from both sides: binary data and
' text with ADODB.Stream, a recordset in memory, MSXML, WMI, the registry through WMI,
' Shell.Application, WScript.Network, and values of every type there and back.
' Nothing is changed on the PC; one temporary file is made and removed.
' run_tests.abs runs this pair and compares the two; by hand it is
'   cscript //nologo difftest9.vbs > vbs9.txt
'   amber.exe difftest9.abs > abs9.txt
Option Explicit
Dim fso, xml, el, st, data, p, x, y, rs, wmi, reg, names, sa, ns, net, d, o, i, k, dt
Set fso = CreateObject("Scripting.FileSystemObject")
p = fso.GetSpecialFolder(2).Path & "\amber_difftest9.dat"

Sub Title(t)
    WScript.Echo ""
    WScript.Echo "=== " & t & " ==="
End Sub
Function Show(v)
    Dim i, c, x, s
    If IsArray(v) Then
        Show = "array"
    ElseIf IsNull(v) Then
        Show = "Null"
    ElseIf IsObject(v) Then
        Show = "object"
    Else
        x = CStr(v) : s = ""
        For i = 1 To Len(x)
            c = AscW(Mid(x, i, 1))
            If c < 32 Or c > 126 Then
                s = s & "<" & Hex(c) & ">"
            Else
                s = s & Mid(x, i, 1)
            End If
        Next
        Show = s
    End If
End Function
Sub T(e)
    Dim r, n, m
    On Error Resume Next
    Err.Clear
    r = Eval(e)
    n = Err.Number
    m = Err.Source & ": " & Err.Description
    On Error GoTo 0
    If n <> 0 Then
        WScript.Echo e & "  ->  error " & n
    Else
        WScript.Echo e & "  ->  " & TypeName(r) & " [" & Show(r) & "]"
    End If
End Sub
Sub S(code)
    Dim r, n, m
    On Error Resume Next
    Err.Clear
    Execute code
    n = Err.Number
    m = Err.Source & ": " & Err.Description
    On Error GoTo 0
    If n <> 0 Then
        WScript.Echo code & "  ->  error " & n & " " & Show(m)
    Else
        WScript.Echo code & "  ->  " & TypeName(r) & " [" & Show(r) & "]"
    End If
End Sub

Title "binary data"
Set xml = CreateObject("MSXML2.DOMDocument.6.0")
Set el = xml.createElement("b") : el.dataType = "bin.base64" : el.text = "AAECA//+gEhlbGxv"
data = el.nodeTypedValue
T "TypeName(data)"
T "VarType(data)"
T "UBound(data)"
T "LBound(data)"
T "LenB(data)"
T "AscB(MidB(data, 9, 1))"
T "AscB(LeftB(data, 1))"
T "InStrB(data, el.nodeTypedValue)"
Set st = CreateObject("ADODB.Stream")
S "st.Type = 1 : st.Open : st.Write data : st.SaveToFile p, 2 : r = st.Size : st.Close"
T "fso.GetFile(p).Size"
S "st.Open : st.LoadFromFile p : x = st.Read : r = TypeName(x) & UBound(x) & st.EOS : st.Close"
S "el.nodeTypedValue = x : r = el.text"
S "st.Open : st.Write x : st.Position = 7 : x = st.Read(3) : r = UBound(x) & st.Position : st.Close"
S "st.Open : r = TypeName(st.Read) : st.Close"
S "st.Type = 2 : st.Charset = ""utf-8"" : st.Open : st.WriteText ""caf"" & ChrW(233) & ChrW(8364), 1 : st.SaveToFile p, 2 : st.Close : r = fso.GetFile(p).Size"
S "st.Open : st.LoadFromFile p : r = st.ReadText(-2) & st.EOS : st.Close"
S "st.Open : st.LoadFromFile ""c:\no such file"""
S "st.Close"
S "st.Close : st.Close"
S "st.NoSuchMember"
S "st.Open 1, 2, 3, 4, 5, 6, 7"
S "Set st = CreateObject(""ADODB.Stream"") : st.Type = 9"
If fso.FileExists(p) Then fso.DeleteFile p

Title "a recordset in memory"
S "Set rs = CreateObject(""ADODB.Recordset"") : rs.CursorLocation = 3 : rs.Fields.Append ""name"", 200, 50 : rs.Fields.Append ""n"", 3 : rs.Fields.Append ""d"", 7, , 32 : rs.Fields.Append ""m"", 6, , 32 : rs.Open : r = rs.State"
S "rs.AddNew : rs(""name"") = ""pear"" : rs(""n"") = 3 : rs(""d"") = DateSerial(2020,3,4) : rs(""m"") = CCur(1.5) : rs.Update : r = rs.RecordCount"
S "rs.AddNew : rs.Fields(""name"").Value = ""apple"" : rs.Fields(1) = 1 : rs.Update : r = rs.RecordCount"
S "rs.AddNew Array(""name"", ""n""), Array(""fig"", 2) : rs.Update : r = rs.RecordCount"
S "rs.Sort = ""n"" : rs.MoveFirst : r = """" : Do Until rs.EOF : r = r & rs(""name"") & rs(""n"") & "" "" : rs.MoveNext : Loop"
S "rs.MoveFirst : r = TypeName(rs(""n"")) & TypeName(rs(""n"").Value) & TypeName(rs(""d"").Value) & rs(1).Name & rs.Fields.Count"
S "r = rs(""n"") + 1"
S "r = rs(""n"") & rs(""name"") & IsNull(rs(""d""))"
S "If rs(""n"") = 1 Then r = ""one"""
S "x = rs(""n"") : r = TypeName(x)"
S "Set x = rs(""n"") : r = TypeName(x) & x"
S "rs.MoveLast : r = rs(""d"") : r = r & TypeName(rs(""m"").Value) & rs(""m"")"
S "rs.MoveFirst : x = rs.GetRows : r = UBound(x, 1) & UBound(x, 2) & x(0, 0) & x(1, 2) & TypeName(x(2, 0)) & TypeName(x(3, 2))"
S "rs.MoveFirst : r = rs.GetString(2, 2, "","", "";"", ""-"")"
S "rs.Filter = ""n > 1"" : r = rs.RecordCount : rs.Filter = 0 : r = r & rs.RecordCount"
S "r = """" : rs.MoveFirst : For Each x In rs.Fields : r = r & x.Name & x.Type & "" "" : Next"
S "r = rs(""nosuch"")"
S "rs.MoveLast : rs.MoveNext : r = rs(""n"")"
S "rs.Close : r = rs.State"

Title "xml"
S "xml.async = False : r = xml.loadXML(""<a><b n='1'>x</b><b n='2'>y</b><c/></a>"")"
S "r = xml.documentElement.childNodes.length & xml.documentElement.nodeName"
S "r = """" : For Each x In xml.selectNodes(""//b"") : r = r & x.text & x.getAttribute(""n"") & x.attributes(0).name : Next"
S "r = xml.selectNodes(""//b"")(1).text & xml.selectNodes(""//b"").item(0).text"
S "r = xml.selectSingleNode(""//b[@n='2']"").text"
S "r = xml.selectSingleNode(""//zz"") Is Nothing"
S "Set x = xml.createElement(""new"") : x.setAttribute ""k"", 5 : x.text = ""a<b"" : xml.documentElement.appendChild x : r = xml.xml"
S "r = xml.documentElement.getAttribute(""none"")"
S "r = xml.loadXML(""<a>"") & xml.parseError.errorCode & xml.parseError.line"
S "r = xml.selectNodes(""["").length"
S "xml.documentElement.appendChild Nothing"
S "r = TypeName(xml) & TypeName(xml.parseError)"
S "r = VarType(xml) & IsObject(xml)"
Sub Changed
    k = k & xml.readyState
End Sub
S "k = """" : xml.onreadystatechange = GetRef(""Changed"") : xml.loadXML ""<a/>"" : r = k"

Title "wmi"
Set wmi = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\cimv2")
T "TypeName(wmi)"
S "r = """" : For Each o In wmi.ExecQuery(""Select Caption, Version, OSArchitecture, NumberOfUsers, LastBootUpTime, Primary From Win32_OperatingSystem"") : r = r & o.Caption & ""|"" & o.Version & ""|"" & o.OSArchitecture & ""|"" & TypeName(o.NumberOfUsers) & TypeName(o.LastBootUpTime) & TypeName(o.Primary) : Next"
S "Set x = wmi.ExecQuery(""Select * From Win32_LogicalDisk"") : r = x.Count & TypeName(x)"
S "r = """" : For Each o In x : r = r & o.DeviceID & o.DriveType & TypeName(o.Size) & TypeName(o.VolumeName) & o.Path_.Class & "" "" : Next"
S "r = """" : For Each o In wmi.ExecQuery(""Select IPAddress, Index From Win32_NetworkAdapterConfiguration"") : r = r & o.Index & TypeName(o.IPAddress) & "" "" : Next"
S "Set o = wmi.Get(""Win32_Process"") : r = o.Path_.Class & o.Methods_.Count & o.Properties_.Count & o.Properties_(""Name"").Name"
S "r = """" : For Each x In wmi.Get(""Win32_BIOS"").Properties_ : r = r & x.Name & x.CIMType & x.IsArray & "" "" : Next"
S "On Error Resume Next : For Each o In wmi.ExecQuery(""Select * From NoSuchClass"") : Next : r = Err.Number : Err.Clear"
S "Set o = wmi.Get(""Win32_LogicalDisk.DeviceID='C:'"") : r = o.Name & o.FileSystem"
S "Set o = wmi.Get(""Win32_LogicalDisk.DeviceID='?:'"")"
Set reg = GetObject("winmgmts:\\.\root\default:StdRegProv")
Const HKLM = &H80000002
S "r = reg.EnumKey(HKLM, ""SOFTWARE\Microsoft\Windows NT"", names) : r = r & TypeName(names) & UBound(names) & names(0)"
S "r = reg.GetStringValue(HKLM, ""SOFTWARE\Microsoft\Windows NT\CurrentVersion"", ""ProductName"", x) : r = r & TypeName(x) & x"
S "r = reg.GetDWORDValue(HKLM, ""SOFTWARE\Microsoft\Windows NT\CurrentVersion"", ""InstallDate"", x) : r = r & TypeName(x) & x"
S "r = reg.GetBinaryValue(HKLM, ""SOFTWARE\Microsoft\Windows NT\CurrentVersion"", ""DigitalProductId4"", x) : r = r & TypeName(x) & UBound(x) & TypeName(x(0))"
S "r = reg.GetStringValue(HKLM, ""SOFTWARE\NoSuchKey"", ""a"", x) : r = r & TypeName(x)"
S "r = reg.EnumValues(HKLM, ""SOFTWARE\Microsoft\Windows NT\CurrentVersion"", names, x) : r = r & UBound(names) & UBound(x) & TypeName(x(0))"
S "Set dt = CreateObject(""WbemScripting.SWbemDateTime"") : dt.SetVarDate DateSerial(2020,3,4) + TimeSerial(13,5,6), False : r = dt.Value"
S "r = dt.GetVarDate(False)"
S "r = dt.Year & dt.Month & TypeName(dt.Hours)"

Title "shell and network"
S "Set sa = CreateObject(""Shell.Application"") : Set ns = sa.NameSpace(fso.GetSpecialFolder(0).Path) : r = ns.Title & TypeName(ns) & TypeName(sa)"
S "x = fso.GetSpecialFolder(0).Path : Set ns = sa.NameSpace(x) : r = ns.Self.Path & ns.Items.Count"
S "Set o = ns.ParseName(""notepad.exe"") : r = o.Name & o.Path & o.IsFolder & o.Size & TypeName(o.ModifyDate) & o.Type"
S "r = ns.GetDetailsOf(o, 1) & ns.GetDetailsOf(Null, 0) & ns.GetDetailsOf(o, 0)"
S "r = o.ExtendedProperty(""System.FileVersion"")"
S "r = sa.NameSpace(0).Title"
S "r = sa.NameSpace(""c:\no such folder"") Is Nothing"
S "Set net = CreateObject(""WScript.Network"") : r = net.UserName & net.ComputerName & net.UserDomain & TypeName(net)"
S "r = net.EnumNetworkDrives.Count & net.EnumPrinterConnections.Count"
S "r = """" : Set x = net.EnumPrinterConnections : For i = 0 To x.Count - 1 Step 2 : r = r & x.Item(i) & ""="" & x.Item(i + 1) & ""|"" : Next"

Title "values there and back"
Set d = CreateObject("Scripting.Dictionary")
For Each k In Array("Empty", "Null", "1", "70000", "CByte(5)", "CSng(1.5)", "2.5", "CCur(3.25)", "CDate(5.5)", """text""", """""", "True", "Array(1, ""a"", Null)", "Array(Array(1), 2)", "Split(""a b"")", "Array()", "-1", "&HFFFFFFFF", "1E300", "Now - Now")
    S "d.RemoveAll : d.Add ""k"", " & k & " : x = d.Item(""k"") : r = TypeName(x) & VarType(x) : If IsArray(x) Then r = r & UBound(x)"
Next
S "ReDim y(1, 2) : y(1, 2) = ""end"" : d(""k"") = y : x = d(""k"") : r = UBound(x, 1) & UBound(x, 2) & x(1, 2)"
S "Set d(""k"") = Nothing : r = TypeName(d(""k"")) & (d(""k"") Is Nothing)"
S "Set d(""k"") = fso : r = TypeName(d(""k"")) & d(""k"").GetFileName(""c:\x.y"")"
S "d(""k"") = Array(1, 2) : x = d(""k"") : x(0) = 9 : r = d(""k"")(0)"
S "d(""k"") = 5 : d(""k"") = d(""k"") + 1 : r = d(""k"")"
S "r = d.Item"
S "r = d(1, 2)"
S "d.CompareMode = ""x"""
S "r = d.Count(1)"
S "Set x = d.Keys"
S "d.Exists"
S "r = d.Exists(""k"") & d.eXISTS(""K"")"
S "For Each x In d : r = x : Next"
S "For Each x In CreateObject(""ADODB.Stream"") : Next"
