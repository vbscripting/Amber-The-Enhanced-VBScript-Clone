' difftest6.vbs

' Round 6 -- the details that were still assumed: small numbers, mixed types,
' literal against variable comparisons, dates, Execute, regular expressions,
' Dictionary, paths, streams, registry, and what Quit does with objects.
' run_tests.abs runs this pair and compares the two; by hand it is
'   cscript //nologo difftest6.vbs > vbs6.txt
'   amber.exe difftest6.abs > abs6.txt
Option Explicit

' T shows what an expression gives, S what a few statements leave in r.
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
Sub Report(what, r, n)
    If n <> 0 Then
        WScript.Echo what & "  ->  error " & n
    Else
        WScript.Echo what & "  ->  " & TypeName(r) & " [" & Show(r) & "]"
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
        x = CStr(v) : p = ""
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

Dim d, fso, sh, re, k, v10, n10, vabc, vnull, vtrue, vempty, a2
Set d = CreateObject("Scripting.Dictionary")
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
Set re = New RegExp
v10 = "10" : n10 = 10 : vabc = "abc" : vnull = Null : vtrue = True

Title "numbers as text"
T "1/30"
T "-1/30"
T "1/300"
T "0.00001"
T "0.000012345"
T "1/3*0.00001"
T "0.000000000000001"
T "0.0000000000000001"
T "5/50025*100"
T "0.1+0.2"
T "1/3"
T "2/3"
T "100/3"
T "1E15"
T "1E14"
T "123456789012345.6"
T "12345678901234.56"
T "1E-300"
T "CDbl(""1E300"")"
T "CSng(1/30)"
T "CSng(0.1)"
T "CSng(1/3)"
T "CSng(123456.7)"
T "CSng(1234567.8)"
T "CSng(12345678)"
T "CSng(0.00001)"
T "CDbl(CSng(0.1))"
T "CCur(0.0001)"
T "CCur(-0.5)"
T "CCur(1234567.89125)"
T "CCur(1)/3"
T "CStr(-0.0)"
T "0.5"
T "-0.5"
T "FormatNumber(0.5)"
T "FormatNumber(-0.5, 2, 0)"
T "FormatNumber(1/3, 6)"
T "FormatNumber(1234567.891, 1, -2, -2, 0)"
T "FormatNumber(-1234.5, 2, -2, -1)"
T "FormatPercent(1/3)"
T "FormatPercent(-0.05, 1, 0, -1)"
T "FormatNumber(2.5, 0)"
T "FormatNumber(3.5, 0)"
T "FormatNumber(1E20, 0)"

Title "arithmetic"
T "0/0"
T "1/0"
T "0 Mod 0"
T "1 \ 0"
T "-7 \ 2"
T "-7 Mod 3"
T "7.5 \ 2"
T "2^0.5"
T "-2^2"
T "2^-1"
T "(-8)^(1/3)"
T "2^1024"
T "0^0"
T "2^3^2"
T "CByte(255)+CByte(1)"
T "CByte(5)-CByte(6)"
T "CByte(200)*CByte(2)"
T "-CByte(1)"
T "Not CByte(1)"
T "CByte(1) And CByte(3)"
T "CByte(1) Or 256"
T "CByte(7) \ CByte(2)"
T "True+True"
T "-True"
T "Not Empty"
T "Empty+Empty"
T "Empty & Empty"
T "Null & ""x"""
T "Null & Null"
T "Null + 1"
T "True And 1"
T "True Xor Null"
T "False And Null"
T "True Or Null"
T "CCur(1)*1.5"
T "CCur(1)+1"
T "CCur(2)*CCur(3)"
T "CSng(1)*1"
T "CSng(1)*CLng(1)"
T "CSng(1)+CDbl(1)"
T "CInt(1)+CLng(1)"
T "32767+1"
T "CInt(-32768)-1"
T "Abs(CInt(-32768))"
T "200*200"
T "DateSerial(2020,1,1)-1"
T "DateSerial(2020,1,1)*1"
T "DateSerial(2020,1,2)-DateSerial(2020,1,1)"
T "DateSerial(2020,1,1)+True"
T "-DateSerial(1900,1,1)"
T "Int(DateSerial(2020,1,1)+0.5)"
T "Abs(CDate(-1))"
T """5"" + 3"
T """5"" + ""3"""
T """5"" * ""3"""
T """5"" - 3"
T "-""5"""
T """abc"" + 1"
T "Int(""2.5"")"
T "Int(-2.5)"
T "Fix(-2.5)"
T "Round(2.5)"
T "Round(-0.55,1)"
T "Round(1234.5,-2)"
T "Sgn(-0.1)"
T "Sqr(-1)"
T "Log(0)"
T "Exp(710)"
T "Hex(-1)"
T "Hex(255.5)"
T "Hex(CLng(-1))"
T "Oct(-8)"
T "Hex(""&HFF"")"
T "CInt(""&HFF"")"
Function Bump(ByRef x)
    x = x + 1
    Bump = x
End Function
S "k = 1 : r = k + Bump(k)"
S "k = 1 : r = Bump(k) + k"
S "k = 1 : r = k & Bump(k)"
S "k = 1 : r = Bump((k)) + k"

Title "comparing"
T "v10 = 10"
T "v10 = n10"
T "v10 > 9"
T "v10 > n10"
T "v10 < n10"
T """10"" = 10"
T """10"" = n10"
T "vabc = 1"
T "vabc > n10"
T "vabc < n10"
T "n10 = ""10"""
T "n10 = ""10.0"""
T "n10 < ""9"""
T "vempty = """""
T "vempty = 0"
T "vempty = False"
T "vempty < 1"
T "vempty = Null"
T "vnull = vnull"
T "vtrue = -1"
T "vtrue = ""True"""
T "vtrue = 1"
T "v10 = ""10 """
T """a"" < ""B"""
T """a"" = ""A"""
T "v10 = CDbl(10)"
T "CDbl(""10"") = v10"
T "n10 = CDate(10)"
T "v10 = CDate(10)"
T "CSng(0.1) = 0.1"
T "CSng(0.1) = CDbl(0.1)"
T "CCur(0.1) = 0.1"
S "Select Case v10 : Case 10 : r = ""number"" : Case ""10"" : r = ""text"" : Case Else : r = ""none"" : End Select"
S "Select Case n10 : Case ""10"" : r = ""text"" : Case 10 : r = ""number"" : Case Else : r = ""none"" : End Select"
S "Select Case Null : Case Null : r = ""null"" : Case Else : r = ""else"" : End Select"
S "If Null Then r = 1 Else r = 2"
S "If ""x"" Then r = 1 Else r = 2"
S "If ""1"" Then r = 1 Else r = 2"
S "If Nothing Is Nothing Then r = 1"

Title "errors"
Sub Leaves(how)
    On Error Resume Next
    k = 1 / 0
    If how = 1 Then Exit Sub
End Sub
Sub Fails
    k = 1 / 0
    k = "not reached"
End Sub
S "Leaves 1 : r = Err.Number"
S "Leaves 2 : r = Err.Number"
S "k = 0 : Fails : r = Err.Number & "" "" & k"
S "Err.Raise 5 : r = 1"
S "Err.Raise 1000, ""me"", ""text"" : r = Err.Source & Err.Description & Err.Number : Err.Clear"
S "Err.Raise 0"
S "Err.Raise 70000"
S "Err.Raise -5"
S "k = 1/0 : On Error Resume Next : r = Err.Number"
S "k = 1/0 : r = Err.Number : Err.Clear"
S "r = TypeName(Err)"
S "r = VarType(Err)"
S "r = Err"
S "r = CStr(Err)"
S "Dim q : Set q = Nothing : r = q.x"
S "Dim q : q = 5 : r = q.x"
S "Dim q : q = 5 : r = q(1)"
S "Dim q : Set q = 5"
S "Dim q : q = Empty : r = q.x"
S "NoSuchSub 1"
S "r = NoSuchFunction(1)"
S "Dim q : q = Array(1) : r = q(5)"
S "Dim q : q = Array(1) : r = q(0,0)"
S "Dim q : q = Array(1) : r = q"
S "r = CreateObject(""No.Such.Thing"")"
S "x = "
S "Dim 5"
S "If"
S "Next"
S "r = (1"
S "End Sub"
S "Loop"
S "r = ""abc"
S "r = 1 2"
S "For i = 1"
S "Exit For"
S "Const cq = 1 : cq = 2"
S "Set r = 1"

Title "text"
T "InStr(5, ""abc"", """")"
T "InStr("""", """")"
T "InStr(1, ""abc"", """")"
T "InStrRev(""abc"", """")"
T "InStrRev("""", """")"
T "InStr(0, ""abc"", ""a"")"
T "InStr(""aBc"", ""b"")"
T "InStr(1, ""aBc"", ""b"", 1)"
T "InStrRev(""abcabc"", ""c"", 5)"
T "InStrRev(""abc"", ""c"", 9)"
T "Replace(""aaaa"", ""a"", ""b"", 3)"
T "Replace(""aaaa"", ""a"", ""b"", 1, 2)"
T "Replace(""abc"", """", ""x"")"
T "Replace(""abc"", ""B"", ""x"", 1, -1, 1)"
T "Replace("""", ""a"", ""b"")"
T "Replace(Null, ""a"", ""b"")"
T "Split("""")"
T "Split(""a b  c"")"
T "Split(""a,b,c"", "","", 2)"
T "Split(""abc"", """")"
T "Split(""aXbxc"", ""x"", -1, 1)"
T "Join(Array(1, 2.5, ""x""))"
T "Join(Array(1, Null))"
T "Join(Array())"
T "Filter(Array(""abc"", ""ABD"", ""x""), ""ab"", True, 1)"
T "Filter(Array(""a""), ""z"")"
T "Mid(""abc"", 0)"
T "Mid(""abc"", 9)"
T "Mid(""abc"", 2, 0)"
T "Left(""abc"", -1)"
T "Left(""abc"", 2.5)"
T "Right(""abc"", 9)"
T "String(3, 65)"
T "String(3, ""xy"")"
T "String(2, """")"
T "Space(-1)"
T "Asc("""")"
T "Chr(65.5)"
T "StrComp(""a"", ""B"")"
T "StrComp(""a"", ""B"", 1)"
T "StrComp(Null, ""a"")"
T "LCase(12.5)"
T "Trim(vbTab & "" x "")"
T "Len(12345)"
T "Len(Null)"
T "LenB(""abc"")"
T "Escape(""a b"" & ChrW(233) & ChrW(8364) & ""@*_+-./"")"
T "Unescape(""%u20AC%E9%zz%4"")"
T "CStr(vnull)"
T "CBool(""x"")"
T "CBool(""0"")"
T "CBool(""False"")"
T "CInt(""1.5"")"
T "CInt(2.5)"
T "CInt(32768)"
T "CLng("" 12 "")"
T "CDbl("""")"
T "CLng(Empty)"
T "CByte(-1)"
T "CByte(255.4)"
T "IsNumeric("""")"
T "IsNumeric(Empty)"
T "IsNumeric(""1e5"")"
T "IsNumeric(""&HFG"")"
T "IsNumeric("" 5 "")"
T "IsNumeric(""5-"")"
T "IsNumeric(""(5)"")"
T "CDbl(""(5)"")"
T "CDbl(""5-"")"

Title "dates"
T "CDbl(CDate(-1.25))"
T "Hour(CDate(-1.25))"
T "CDate(1E10)"
T "DateSerial(99,1,1)"
T "DateSerial(29,1,1)"
T "DateSerial(30,1,1)"
T "DateSerial(2020,14,-5)"
T "DateSerial(2021,2,29)"
T "DateSerial(100,1,1)"
T "DateSerial(10000,1,1)"
T "TimeSerial(25,61,61)"
T "TimeSerial(0,0,-1)"
T "CDbl(TimeSerial(-1,0,0))"
T "DateAdd(""m"", 1, DateSerial(2021,1,31))"
T "DateAdd(""m"", -1, DateSerial(2021,3,31))"
T "DateAdd(""yyyy"", 1, DateSerial(2020,2,29))"
T "DateAdd(""q"", 1, DateSerial(2020,11,30))"
T "DateAdd(""d"", 1.5, DateSerial(2020,1,1))"
T "DateAdd(""d"", 2.5, DateSerial(2020,1,1))"
T "DateAdd(""h"", 25, DateSerial(2020,1,1))"
T "DateAdd(""n"", -1, DateSerial(2020,1,1))"
T "DateAdd(""s"", 90, DateSerial(2020,1,1))"
T "DateAdd(""w"", 5, DateSerial(2020,1,3))"
T "DateAdd(""ww"", 1, DateSerial(2020,1,1))"
T "DateAdd(""x"", 1, 0)"
T "DateAdd(""D"", 1, 0)"
Dim d1, d2 : d1 = DateSerial(2020,12,31) + TimeSerial(23,59,30) : d2 = DateSerial(2021,1,4) + TimeSerial(0,0,15)
T "DateDiff(""yyyy"", d1, d2)"
T "DateDiff(""q"", d1, d2)"
T "DateDiff(""m"", d1, d2)"
T "DateDiff(""d"", d1, d2)"
T "DateDiff(""y"", d1, d2)"
T "DateDiff(""w"", d1, d2)"
T "DateDiff(""ww"", d1, d2)"
T "DateDiff(""ww"", d1, d2, 2)"
T "DateDiff(""h"", d1, d2)"
T "DateDiff(""n"", d1, d2)"
T "DateDiff(""s"", d1, d2)"
T "DateDiff(""h"", d2, d1)"
T "DateDiff(""n"", d2, d1)"
T "DateDiff(""ww"", d2, d1)"
T "DateDiff(""w"", d2, d1)"
T "DateDiff(""w"", DateSerial(2020,1,1), DateSerial(2020,1,8))"
Dim y, f, w
For Each y In Array(2015, 2016, 2020, 2021, 2023)
    For f = 0 To 7 Step 3
        For w = 0 To 3
            T "Array(DatePart(""ww"", DateSerial(" & y & ",1,1), " & f & ", " & w & "), DatePart(""ww"", DateSerial(" & y & ",1,4), " & f & ", " & w & "), DatePart(""ww"", DateSerial(" & y & ",12,31), " & f & ", " & w & "))"
        Next
    Next
Next
T "DatePart(""ww"", d2)"
T "DatePart(""w"", d2)"
T "DatePart(""w"", d2, 2)"
T "DatePart(""y"", d2)"
T "DatePart(""q"", d1)"
T "DatePart(""h"", d1)"
T "DatePart(""x"", d1)"
T "Weekday(d1, 2)"
T "Weekday(d1, 0)"
T "Weekday(d1, 8)"
T "MonthName(3)"
T "MonthName(3, True)"
T "MonthName(13)"
T "WeekdayName(1)"
T "WeekdayName(1, True)"
T "WeekdayName(1, False, 1)"
T "WeekdayName(8)"
T "IsDate(""31/12/2020"")"
T "IsDate(""12/31/2020"")"
T "IsDate(""2020-12-31"")"
T "IsDate(""2020-13-31"")"
T "IsDate(""1:2:3"")"
T "IsDate(""25:00"")"
T "IsDate(""1.5"")"
T "IsDate(5)"
T "IsDate("""")"
T "IsDate(""March 5"")"
T "IsDate(""5 mar 2020"")"
T "CDbl(CDate(""2020-02-03""))"
T "CDbl(CDate(""3/2/2020""))"
T "CDbl(CDate(""2/3/20""))"
T "CDbl(CDate(""10:30 PM""))"
T "CDbl(CDate(""2020-02-03 10:30""))"
T "CDbl(CDate(""3 feb 2020""))"
T "CDbl(DateValue(""3/2/2020 10:30""))"
T "CDbl(TimeValue(""3/2/2020 10:30""))"
T "CDate(""abc"")"
T "CDate("""")"
T "CStr(DateSerial(2020,3,4))"
T "CStr(TimeSerial(13,5,0))"
T "CStr(DateSerial(2020,3,4) + TimeSerial(13,5,0))"
T "CStr(CDate(0))"
T "CStr(CDate(0.5))"
T "CStr(CDate(1.5))"
T "FormatDateTime(d1)"
T "FormatDateTime(d1, 1)"
T "FormatDateTime(d1, 2)"
T "FormatDateTime(d1, 3)"
T "FormatDateTime(d1, 4)"
T "FormatDateTime(d1, 5)"
T "CDbl(#3/4/2020#)"
T "CDbl(#13:05:00#)"
T "CDbl(#2020-03-04 1:05 PM#)"
T "#31/12/2020# = DateSerial(2020,12,31)"

Title "arrays"
S "Dim q() : r = UBound(q)"
S "Dim q(2) : q(1.5) = 7 : r = q(2)"
S "Dim q(2) : q(0.5) = 7 : r = q(0)"
S "Dim q(2) : q(""1"") = 7 : r = q(1)"
S "ReDim q(-1) : r = UBound(q)"
S "ReDim q(-2) : r = UBound(q)"
S "ReDim q(2,3) : ReDim Preserve q(3,3)"
S "ReDim q(2,3) : q(1,1) = 5 : ReDim Preserve q(2,5) : r = q(1,1) & UBound(q,2)"
S "r = UBound(5)"
S "r = UBound(Array())"
S "r = UBound(Array(1), 2)"
S "r = UBound(Array(1), 0)"
S "Dim q, p : q = Array(1,2) : p = q : p(0) = 9 : r = q"
S "Dim q : q = Array(Array(1,2),3) : q(0)(1) = 9 : r = q"
S "Dim q, p : q = Array(1,2) : For Each p In q : p = 0 : Next : r = q"
S "Dim q(3) : q(1) = 1 : Erase q : r = q"
S "ReDim q(3) : Erase q : r = UBound(q)"
S "Dim q : q = Array(1,2) : Bump q(1) : r = q"
S "Dim q : q = Array(1,2) : Bump (q(1)) : r = q"
S "Dim q(1) : r = VarType(q) & TypeName(q)"
S "Dim q(2) : q = 5 : r = q"
S "r = Array(1,2)(1)"
S "r = IsArray(Split(""a""))"
S "r = Array(1) = Array(1)"
S "For k = 1 To 3 : Next : r = k"
S "r = 0 : For k = 3 To 1 : r = r + 1 : Next : r = r & k"
S "r = 0 : For k = 0.1 To 0.5 Step 0.1 : r = r + 1 : Next"
S "r = 0 : For k = 1 To 5 : k = k + 1 : r = r + 1 : Next"
S "For k = 3 To 1 Step -1 : Next : r = k"
S "k = 5 : For k = k To k + 2 : r = r & k : Next"
S "For Each k In 5 : Next"
S "For Each k In Array() : r = 1 : Next"
S "For k = 1 To ""x"" : Next"

Title "Execute and Eval"
S "Execute ""r = 1 : r = r + 1"""
S "Dim q : q = 1 : Execute ""q = 2"" : r = q"
S "Dim q : q = 1 : ExecuteGlobal ""k = 77"" : r = k"
S "k = 3 : r = Eval(""k = 3"")"
S "r = Eval(""1 +"")"
S "r = Eval("""")"
S "r = Eval(""Bump(k)"")"
S "Execute """""
S "Execute ""Function Twice(x) : Twice = 2 * x : End Function"" : r = Twice(4)"
S "r = Twice(4)"
S "ExecuteGlobal ""Function Thrice(x) : Thrice = 3 * x : End Function"" : r = Thrice(4)"
S "r = Thrice(5)"
S "Dim q : Set q = GetRef(""Bump"") : k = 1 : r = q(k) & k"
S "Dim q : Set q = GetRef(""NoSuch"")"
S "r = TypeName(GetRef(""Bump""))"
S "Execute ""Class Late : Public v : End Class"" : Dim q : Set q = New Late : q.v = 4 : r = q.v"

Title "classes"
Class Box
    Public plain
    Private hidden
    Private items(3)
    Public Default Property Get Value
        Value = plain
    End Property
    Public Property Let Value(x)
        plain = x
    End Property
    Public Property Get Item(i)
        Item = items(i)
    End Property
    Public Property Let Item(i, x)
        items(i) = x
    End Property
    Public Function Both(x, y)
        Both = x & y & plain
    End Function
    Private Sub Secret
    End Sub
    Public Property Get Mine
        Set Mine = Me
    End Property
End Class
Dim b1, b2 : Set b1 = New Box : Set b2 = New Box : b1.plain = 5 : b2.plain = 6
T "b1"
T "b1 + 1"
T "b1 & b2"
T "b1.Both(1, 2)"
T "b1.hidden"
T "b1.Secret"
T "b1.nothere"
T "b1 Is b2"
T "b1.Mine Is b1"
T "TypeName(b1)"
T "VarType(b1)"
T "IsObject(b1)"
T "b1 = 5"
T "b1 = b2"
T "New Box Is Nothing"
S "b1.Item(2) = ""two"" : r = b1.Item(2)"
S "r = b1.Item(9)"
S "Dim q : q = b1 : r = TypeName(q) & q"
S "Dim q : Set q = b1 : q.plain = 8 : r = b1.plain"
S "b1 = 9 : r = TypeName(b1)"
S "Set b1 = New Box : b1.plain = ""x"" : b1.Value = ""y"" : r = b1.plain"
S "b1.plain = Array(1,2) : b1.plain(0) = 5 : r = b1.plain"
S "Set b1.plain = b2 : r = b1.plain.plain"
S "With b2 : .plain = 3 : r = .Both(.plain, 1) : End With"
S "r = b2.Both(1)"
S "b2.Mine = 5"
S "Set b2 = Nothing : r = b2 Is Nothing"
S "r = b2.plain"

Title "regular expressions"
Function Rx(p, x)
    Dim m, i, o
    re.Pattern = p : re.Global = True : o = ""
    For Each m In re.Execute(x)
        o = o & m.FirstIndex & ":" & m.Length & ":" & m.Value
        For i = 0 To m.SubMatches.Count - 1
            o = o & "(" & TypeName(m.SubMatches(i)) & " " & m.SubMatches(i) & ")"
        Next
        o = o & " "
    Next
    Rx = o
End Function
Function Rr(p, x, y)
    re.Pattern = p
    re.Global = True
    Rr = re.Replace(x, y)
End Function
T "Rx(""[^]]+"", ""ab]c"")"
T "Rx(""[]a]+"", ""a]b"")"
T "Rx(""(x)?\1y"", ""xxy y"")"
T "Rx(""(x)?y"", ""y"")"
T "Rx(""(?:(a)|b)*"", ""ab"")"
T "Rx(""(a|(b))+"", ""ba"")"
T "Rx(""[\s-0-9]+"", ""a 1-2 b"")"
T "Rx(""\1(a)"", ""aa"")"
T "Rx(""a*"", ""baa"")"
T "Rx(""\w+"", ""a"" & ChrW(233) & ""b"")"
T "Rx(""^b$"", ""a"" & vbLf & ""b"")"
T "Rx(""a{,2}"", ""a{,2}"")"
T "Rx(""(a+)(b*)"", ""aab a"")"
T "Rx(""\x41\u0042"", ""AB"")"
T "Rx(""a.c"", ""a"" & vbLf & ""c a"" & vbCr & ""c abc"")"
T "Rx(""(?=(a))a"", ""a"")"
T "Rx(""(?!a)."", ""ab"")"
T "Rx(""\bx\B"", ""xy x"")"
T "Rx(""[a-c-e]+"", ""a-e"")"
T "Rx(""a|"", ""ba"")"
T "Rx(""(a)|(b)"", ""ab"")"
T "Rx(""\d+?"", ""123"")"
T "Rx(""("", ""a"")"
T "Rx("")"", ""a"")"
T "Rx(""["", ""a"")"
T "Rx(""*a"", ""a"")"
T "Rx(""a**"", ""a"")"
T "Rx(""[z-a]"", ""a"")"
T "Rx(""a{2,1}"", ""a"")"
T "Rx(""(?<=a)b"", ""ab"")"
T "Rx(""(?<n>a)"", ""a"")"
T "Rx(""(?i)a"", ""A"")"
T "Rx(""\"", ""a"")"
T "Rx("""", ""ab"")"
T "Rr(""(b)(c)"", ""abcd"", ""[$2$1]"")"
T "Rr(""b"", ""abc"", ""[$&]"")"
T "Rr(""b"", ""abc"", ""[$`$']"")"
T "Rr(""b"", ""abc"", ""$$"")"
T "Rr(""(b)"", ""abc"", ""$1$2$10$01"")"
T "Rr(""b"", ""abc"", ""$1"")"
T "Rr(""x*"", ""ab"", ""-"")"
T "Rr(""$"", ""ab"", ""!"")"
T "Rr(""b"", ""abc"", 5)"
T "Rr(""b"", ""abc"", Null)"
S "re.IgnoreCase = True : r = Rx(""" & ChrW(233) & """, """ & ChrW(201) & """) : re.IgnoreCase = False"
S "re.MultiLine = True : r = Rx(""^.$"", ""a"" & vbCrLf & ""b"" & vbLf & ""c"") : re.MultiLine = False"
S "r = TypeName(re)"
S "re.Global = False : re.Pattern = ""a"" : r = re.Replace(""aaa"", ""b"")"
S "re.Pattern = ""a"" : r = re.Test(Null)"
S "re.Pattern = ""a"" : r = re.Execute(""b"").Count"
S "r = TypeName(re.Execute(""b""))"

Title "Dictionary"
S "d.RemoveAll : Set d(""a"") = b1 : r = TypeName(d(""a""))"
S "b1.plain = 5 : d(""b"") = b1 : r = TypeName(d(""b""))"
S "d.RemoveAll : d.Add 1, 1 : d.Add 2, 2 : d.Add 3, 3 : r = """" : For Each k In d : r = r & k : d.Remove k : Next : r = r & d.Count"
S "d.Add 1, 1 : d.Add 2, 2 : r = """" : For Each k In d : r = r & k : If k < 4 Then d.Add k + 2, 0" & vbLf & "Next"
S "d.RemoveAll : d.Add Empty, 1 : r = d.Exists(0) & d.Exists("""") & d.Exists(""0"") & d.Exists(Null)"
S "d.RemoveAll : d.Add ""a"", 1 : d.Key(""a"") = ""a"" : r = d.Count"
S "d.Key(""zz"") = 1"
S "d.Remove ""zz"""
S "d.Add ""a"", 2"
S "r = d.Item(""zz"") : r = d.Count & TypeName(d.Item(""zz""))"
S "d.CompareMode = 1"
S "d.RemoveAll : d.CompareMode = 1 : d.Add ""a"", 1 : r = d.Exists(""A"")"
S "d.RemoveAll : d.CompareMode = 0 : r = UBound(d.Keys)"
S "d.Add CDbl(1), ""x"" : r = d.Exists(1) & d.Exists(""1"") & d.Exists(True) & TypeName(d.Keys()(0))"
S "d.Add True, ""y"" : r = d.Exists(-1)"
S "r = TypeName(d.Count) & TypeName(d.CompareMode) & TypeName(d)"
S "d(CDate(5)) = 1 : r = d.Exists(5)"

Title "paths"
T "fso.BuildPath(""c:\a"", """")"
T "fso.BuildPath("""", ""b"")"
T "fso.BuildPath(""c:\a\"", ""\b"")"
T "fso.BuildPath(""c:"", ""b"")"
T "fso.BuildPath(""c:\a/"", ""b"")"
For Each k In Array("\\srv\share", "\\srv\share\", "\\srv\share\x", "\\srv\share\x\y.txt", "c:\a\b.", "c:\.x", "c:\", "c:x", "a.b.c", "a\", "a/b", "", ".", "..", "c:\a\\b", "c:\a b\c d.e f")
    T "fso.GetParentFolderName(""" & k & """)"
    T "fso.GetFileName(""" & k & """)"
    T "fso.GetBaseName(""" & k & """)"
    T "fso.GetExtensionName(""" & k & """)"
    T "fso.GetDriveName(""" & k & """)"
Next
T "fso.GetAbsolutePathName(""c:\a\..\b\.\c"")"
T "fso.GetAbsolutePathName(""c:\a\"")"
T "fso.GetAbsolutePathName(""c:/a//b"")"
T "fso.GetAbsolutePathName(""\\srv\share\a\.."")"
T "fso.GetAbsolutePathName(""c:\a. "")"
T "Len(fso.GetTempName)"
T "fso.FileExists("""")"
T "fso.FolderExists("""")"
T "fso.FolderExists(""c:"")"
T "fso.FolderExists(""c:\windows\"")"
T "fso.FileExists(""c:\windows"")"
T "fso.DriveExists(""c:\windows"")"
T "fso.GetDrive(""c:\windows"").Path"
T "fso.GetDrive(""c"").Path"
T "fso.GetFolder(""c:\"").Name"
T "fso.GetFolder(""c:\windows"").Name"
T "fso.GetFolder(""c:\windows"").ParentFolder.Path"
T "fso.GetFolder(""C:\WINDOWS\"").Path"
T "fso.GetFolder(""c:\windows"").Drive.Path"
T "fso.GetFolder(""c:\"").IsRootFolder"
T "fso.GetFolder(""c:\nosuch"")"
T "fso.GetFile(""c:\nosuch"")"
T "fso.GetFile(""c:\windows"")"
T "fso.GetSpecialFolder(3)"

Title "files"
Dim tmp : tmp = fso.GetSpecialFolder(2).Path & "\amber_difftest6"
If fso.FolderExists(tmp) Then fso.DeleteFolder tmp, True
fso.CreateFolder tmp
Sub Put(name, x)
    Dim t
    Set t = fso.CreateTextFile(tmp & "\" & name, True)
    t.Write x
    t.Close
End Sub
Put "a.txt", "one" & vbCrLf & "two" & vbCr & "2" & vbLf & vbLf & "end" : Put "empty.txt", ""
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\a.txt"") : r = """" : Do Until q.AtEndOfStream : r = r & q.Line & "","" & q.Column & ""["" & q.ReadLine & ""]"" : Loop : r = r & q.Line & "","" & q.Column : q.Close"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\a.txt"") : r = q.Read(4) & q.Line & q.Column & q.AtEndOfLine : r = r & q.Read(1) & q.Line & q.Column : q.Skip 2 : r = r & q.Read(1) : q.SkipLine : r = r & ""["" & q.ReadAll & ""]"" & q.Line & q.Column & q.AtEndOfStream & q.AtEndOfLine : q.Close"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\empty.txt"") : r = q.AtEndOfStream : q.ReadAll"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\empty.txt"") : r = q.ReadLine"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\empty.txt"") : r = q.Read(1)"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\empty.txt"") : q.SkipLine"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\empty.txt"") : q.Skip 1"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\a.txt"") : r = q.Read(-1)"
S "Dim q : Set q = fso.OpenTextFile(tmp & ""\a.txt"") : q.Write ""x"""
S "Dim q : Set q = fso.CreateTextFile(tmp & ""\b.txt"") : q.Write ""ab"" : r = q.Line & q.Column : q.WriteLine ""c"" : r = r & q.Line & q.Column : q.WriteBlankLines 2 : r = r & q.Line & q.Column : q.Close"
S "Dim q : Set q = fso.CreateTextFile(tmp & ""\b.txt"") : q.Close : q.Write ""x"""
S "Dim q : Set q = fso.CreateTextFile(tmp & ""\b.txt"") : q.Close : q.Close"
S "Dim q : Set q = fso.CreateTextFile(tmp & ""\b.txt"") : r = q.ReadLine"
S "Dim q : Set q = fso.CreateTextFile(tmp & ""\b.txt"") : q.Write Null"
S "Dim q : Set q = fso.CreateTextFile(tmp & ""\b.txt"") : q.WriteLine True : q.WriteLine 1.5 : q.Close : r = fso.OpenTextFile(tmp & ""\b.txt"").ReadAll"
S "r = fso.GetFile(tmp & ""\a.txt"").Size"
S "r = fso.GetFile(tmp & ""\a.txt"").Attributes"
S "r = fso.GetFile(tmp & ""\a.txt"").Type"
S "r = TypeName(fso.GetFile(tmp & ""\a.txt"").DateLastModified)"
S "r = fso.GetFile(tmp & ""\A.TXT"").Name"
S "r = fso.GetFolder(tmp).Files.Count"
S "r = fso.GetFolder(tmp).Files(""a.txt"").Name"
S "r = fso.GetFolder(tmp).Files(""zz"").Name"
S "r = fso.GetFolder(tmp).Files.Item(1).Name"
S "r = """" : For Each k In fso.GetFolder(tmp).Files : r = r & k.Name & "" "" : Next"
S "r = fso.GetFolder(tmp).Size"
S "r = fso.GetFolder(tmp & ""\"").Path = tmp"
S "r = TypeName(fso.GetFolder(tmp)) & TypeName(fso.GetFolder(tmp).Files) & TypeName(fso.GetFolder(tmp).SubFolders) & TypeName(fso.Drives)"
S "fso.OpenTextFile """""
S "fso.CreateTextFile """""
S "fso.CreateFolder """""
S "fso.GetFile """""
S "fso.GetFolder """""
S "fso.DeleteFile """""
S "fso.CreateTextFile tmp & ""\a?b"""
S "fso.OpenTextFile tmp & ""\a?b"""
S "fso.OpenTextFile tmp & ""\a:b:c"", 2, True"
S "fso.CreateFolder tmp & ""\a?b"""
S "fso.CreateTextFile tmp"
S "fso.OpenTextFile tmp"
S "fso.OpenTextFile tmp & ""\zz.txt"""
S "fso.OpenTextFile tmp & ""\zz\zz.txt"""
S "fso.OpenTextFile tmp & ""\a.txt"", 5"
S "fso.CreateFolder tmp"
S "fso.CreateFolder tmp & ""\x\y"""
S "fso.DeleteFile tmp & ""\zz*"""
S "fso.DeleteFolder tmp & ""\zz"""
S "fso.CopyFile tmp & ""\a.txt"", tmp & ""\c.txt"" : fso.CopyFile tmp & ""\a.txt"", tmp & ""\c.txt"", False"
S "fso.CopyFile tmp & ""\zz"", tmp & ""\c.txt"""
S "fso.CopyFile tmp & ""\zz*"", tmp & ""\"""
S "fso.CopyFile tmp & ""\a.txt"", tmp & ""\no\c.txt"""
S "fso.MoveFile tmp & ""\a.txt"", tmp & ""\c.txt"""
S "fso.CopyFolder tmp & ""\"", tmp & ""2"""
S "fso.DeleteFolder tmp & ""\"""
S "r = fso.FolderExists(tmp)"
S "fso.GetFile(tmp & ""\a.txt"").Name = ""n.txt"" : r = fso.FileExists(tmp & ""\n.txt"")"
If fso.FolderExists(tmp) Then fso.DeleteFolder tmp, True
If fso.FolderExists(tmp & "2") Then fso.DeleteFolder tmp & "2", True

Title "shell"
Const KEY = "HKCU\Software\AmberDiffTest6\"
S "sh.RegWrite KEY & ""ex"", ""%windir%\x"", ""REG_EXPAND_SZ"" : r = LCase(sh.RegRead(KEY & ""ex"")) = LCase(sh.ExpandEnvironmentStrings(""%windir%\x""))"
S "sh.RegWrite KEY & ""n"", 12 : r = sh.RegRead(KEY & ""n"")"
S "sh.RegWrite KEY & ""w"", 4294967295, ""REG_DWORD"" : r = sh.RegRead(KEY & ""w"")"
S "sh.RegWrite KEY & ""w"", -1, ""REG_DWORD"" : r = sh.RegRead(KEY & ""w"")"
S "sh.RegWrite KEY & ""b"", 258, ""REG_BINARY"" : r = sh.RegRead(KEY & ""b"")"
S "r = TypeName(sh.RegRead(KEY & ""b""))"
S "sh.RegWrite KEY, ""dflt"" : r = sh.RegRead(KEY)"
S "r = sh.RegRead(KEY & ""none"")"
S "r = sh.RegRead(""HKCU\Software\NoSuchKeyAtAll\"")"
S "r = sh.RegRead(""HKXX\a"")"
S "sh.RegWrite KEY & ""m"", 1, ""REG_MULTI_SZ"""
S "sh.RegWrite KEY & ""q"", 1, ""NONSENSE"""
S "sh.RegDelete KEY & ""none"""
S "sh.RegDelete KEY : r = 1"
S "sh.RegDelete KEY"
S "r = sh.ExpandEnvironmentStrings(""%nosuchvar%|%"")"
S "r = sh.Environment(""Process"")(""nosuchvar"")"
S "sh.Environment(""Process"")(""AMBER_T"") = ""x"" : r = sh.ExpandEnvironmentStrings(""%AMBER_T%"")"
S "sh.Environment(""Process"").Remove ""AMBER_T"" : r = sh.Environment(""Process"")(""AMBER_T"")"
S "r = sh.Environment(""nonsense"")(""x"")"
S "r = sh.Environment(""OS"")"
S "r = sh.Environment(""User"").Count = sh.Environment.Count"
S "r = TypeName(sh.Environment) & TypeName(sh.SpecialFolders) & TypeName(sh)"
S "r = sh.Run(""cmd /c exit 3"", 0, True)"
S "r = sh.Run(""cmd /c exit 3"", 0)"
S "r = sh.Run(""nosuchprogram_x"", 0, True)"
S "r = sh.Exec(""nosuchprogram_x"")"
S "Dim q : Set q = sh.Exec(""cmd /c echo out& echo err>&2& exit 7"") : r = q.StdOut.ReadAll & q.StdErr.ReadAll : Do While q.Status = 0 : WScript.Sleep 20 : Loop : r = r & q.Status & q.ExitCode"
S "Dim q : Set q = sh.Exec(""cmd /c set /p x=& call echo %x%"") : q.StdIn.WriteLine ""hi"" : q.StdIn.Close : r = TypeName(q) & TypeName(q.StdOut)"
S "sh.CurrentDirectory = ""c:\nosuchdir"""
S "sh.CreateShortcut ""c:\x.txt"""
S "r = sh.CreateShortcut(""c:\x.lnk"").IconLocation & sh.CreateShortcut(""c:\x.lnk"").WindowStyle & sh.CreateShortcut(""c:\x.lnk"").HotKey"
S "Dim q : Set q = sh.CreateShortcut(""c:\x.lnk"") : q.HotKey = ""CTRL+ALT+F"" : r = q.HotKey : q.TargetPath = ""c:\a\..\b\"" : r = r & q.TargetPath"
S "r = sh.SpecialFolders(""nonsense"")"
S "r = sh.SpecialFolders.Count > 5"

Title "this PC"
T "fso.GetFile(sh.ExpandEnvironmentStrings(""%windir%\notepad.exe"")).Size"
T "fso.GetFile(sh.ExpandEnvironmentStrings(""%windir%\notepad.exe"")).Type"
T "fso.GetFile(sh.ExpandEnvironmentStrings(""%windir%\notepad.exe"")).Attributes"
T "fso.GetFile(sh.ExpandEnvironmentStrings(""%windir%\notepad.exe"")).ShortName"
T "fso.GetFile(sh.ExpandEnvironmentStrings(""%windir%\notepad.exe"")).ShortPath"
T "fso.GetFile(sh.ExpandEnvironmentStrings(""%windir%\notepad.exe"")).DateCreated"
T "fso.GetFile(sh.ExpandEnvironmentStrings(""%windir%\notepad.exe"")).DateLastModified"
T "fso.GetFileVersion(sh.ExpandEnvironmentStrings(""%windir%\notepad.exe""))"
T "fso.GetFileVersion(sh.ExpandEnvironmentStrings(""%windir%\win.ini""))"
T "fso.GetFile(sh.ExpandEnvironmentStrings(""%windir%\win.ini"")).Type"
T "fso.GetFolder(sh.ExpandEnvironmentStrings(""%ProgramFiles%"")).ShortName"
T "fso.GetFolder(sh.ExpandEnvironmentStrings(""%ProgramFiles%"")).Type"
T "fso.GetFolder(sh.ExpandEnvironmentStrings(""%ProgramFiles%"")).Attributes"
T "fso.GetFolder(sh.ExpandEnvironmentStrings(""%ProgramFiles%"")).DateCreated"
T "fso.GetFolder(sh.ExpandEnvironmentStrings(""%windir%"")).Files.Count"
T "fso.GetFolder(sh.ExpandEnvironmentStrings(""%windir%"")).SubFolders.Count"
T "fso.GetFolder(""C:\"").Type"
T "fso.GetFolder(""C:\"").Attributes"
T "fso.GetSpecialFolder(0).Path"
T "fso.GetSpecialFolder(1).Path"
T "fso.GetSpecialFolder(2).Path"
T "fso.FileExists(""C:\pagefile.sys"")"
T "fso.Drives.Count"
For Each k In fso.Drives
    WScript.Echo k.Path & " " & k.DriveLetter & " type " & k.DriveType & " ready " & CStr(k.IsReady)
    T "fso.GetDrive(""" & k.Path & """).FileSystem"
    T "fso.GetDrive(""" & k.Path & """).VolumeName"
    T "fso.GetDrive(""" & k.Path & """).SerialNumber"
    T "fso.GetDrive(""" & k.Path & """).TotalSize"
    T "TypeName(fso.GetDrive(""" & k.Path & """).FreeSpace)"
    T "TypeName(fso.GetDrive(""" & k.Path & """).AvailableSpace)"
    T "fso.GetDrive(""" & k.Path & """).ShareName"
    T "fso.GetDrive(""" & k.Path & """).RootFolder.Path"
    T "fso.GetDrive(""" & k.Path & """)"
Next
T "sh.SpecialFolders.Count"
For Each k In sh.SpecialFolders
    WScript.Echo Show(k)
Next
For Each k In Array("AllUsersDesktop", "AllUsersStartMenu", "AllUsersPrograms", "AllUsersStartup", "Desktop", "Favorites", "Fonts", "MyDocuments", "NetHood", "PrintHood", "Programs", "Recent", "SendTo", "StartMenu", "Startup", "Templates", "AppData", "desktop", "Windows")
    T "sh.SpecialFolders(""" & k & """)"
Next
T "sh.Environment(""System"").Count"
T "sh.Environment(""User"").Count"
T "sh.Environment(""Volatile"").Count"
T "sh.Environment(""System"")(""ComSpec"")"
T "sh.Environment(""User"")(""TEMP"")"
T "sh.Environment(""System"").Item(""windir"")"
For Each k In sh.Environment("System")
    WScript.Echo Left(k, InStr(2, k, "=") - 1)
Next
T "sh.RegRead(""HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProductName"")"
T "sh.RegRead(""HKCU\Control Panel\Desktop\WindowMetrics\IconSpacing"")"
T "UBound(sh.RegRead(""HKCU\Control Panel\Desktop\UserPreferencesMask""))"
T "sh.RegRead(""HKCU\Environment\TEMP"")"
T "sh.RegRead(""HKLM\SYSTEM\CurrentControlSet\Control\Session Manager\PendingFileRenameOperations"")"
T "sh.RegRead(""HKLM\SYSTEM\CurrentControlSet\Control\ComputerName\ComputerName\"")"
T "sh.CurrentDirectory"
T "GetLocale"
T "CStr(1234.5)"
T "CStr(TimeSerial(13, 5, 9))"

Title "arguments"
Dim ar : Set ar = WScript.Arguments
WScript.Echo ar.Count, ar.Length, ar.Named.Count, ar.Unnamed.Count
For Each k In ar
    WScript.Echo "[" & Show(k) & "]"
Next
For Each k In ar.Named
    WScript.Echo "named [" & Show(k) & "] = " & TypeName(ar.Named(k)) & " [" & Show(ar.Named(k)) & "]"
Next
For Each k In ar.Unnamed
    WScript.Echo "unnamed [" & Show(k) & "]"
Next
T "WScript.Arguments.Named.Exists(""NAME"")"
T "WScript.Arguments.Named.Exists(""no"")"
T "WScript.Arguments.Named(""no"")"
T "WScript.Arguments(99)"
T "WScript.Arguments(-1)"
T "WScript.Arguments.Unnamed(99)"
T "fso.GetBaseName(WScript.ScriptName)"
T "fso.GetBaseName(WScript.ScriptFullName)"
T "TypeName(WScript.Arguments)"
T "TypeName(WScript.Arguments.Named)"
T "TypeName(WScript.Arguments.Unnamed)"
T "TypeName(WScript.StdOut)"
T "WScript.Interactive"
T "WScript.Timeout"

Title "Echo"
WScript.Echo True, False, 1.5, "x", Empty, "y"
On Error Resume Next
WScript.Echo Null
If Err.Number <> 0 Then WScript.Echo "Echo Null: error " & Err.Number : Err.Clear
WScript.Echo Array(1, 2)
If Err.Number <> 0 Then WScript.Echo "Echo Array: error " & Err.Number : Err.Clear
WScript.Echo DateSerial(2020, 3, 4)
WScript.Echo
WScript.StdOut.WriteLine True
WScript.StdOut.WriteLine 1.5
If Err.Number <> 0 Then WScript.Echo "StdOut: error " & Err.Number : Err.Clear

Title "Rnd"
k = Rnd(-1) : Randomize 42
WScript.Echo Rnd, Rnd, Rnd, Rnd(0)
k = Rnd(-5) : WScript.Echo k, Rnd, Rnd(-5), Rnd(1), TypeName(k)

Title "Quit and Class_Terminate"
Class Goodbye
    Public name
    Private Sub Class_Terminate
        WScript.Echo "terminate " & name
    End Sub
End Class
Dim g1, g2, g3
Set g1 = New Goodbye : g1.name = "first"
Set g3 = New Goodbye : g3.name = "third"
Set g2 = New Goodbye : g2.name = "second"
Sub Leave
    Dim g : Set g = New Goodbye : g.name = "local"
    WScript.Quit 3
End Sub
Leave
