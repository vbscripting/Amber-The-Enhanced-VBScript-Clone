' difftest10.vbs

' Round 10 -- what round 6 to 9 brought to light, and everything around it: zero with
' a sign, the last bits of a calculation, amounts, fractions in dates, week numbers,
' which characters count as the same, scopes, arrays, objects used as values.
' run_tests.abs runs this pair and compares the two; by hand it is
'   cscript //nologo difftest10.vbs > vbs10.txt
'   amber.exe difftest10.abs > abs10.txt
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
' The same for a list: one line, what every expression gives.
Function V(e)
    Dim r
    On Error Resume Next
    Err.Clear
    r = Eval(e)
    If Err.Number <> 0 Then V = "error " & Err.Number Else V = Left(TypeName(r), 3) & " " & Show(r)
    Err.Clear
End Function
Sub L(what, list)
    Dim e, x
    x = what & "  ->  "
    For Each e In list
        x = x & V(e) & " | "
    Next
    WScript.Echo x
End Sub
' A Double to its last bit: fifteen digits, and what they leave out.
Function Bits(d)
    Dim x
    x = CStr(d)
    Bits = x & " " & CStr(d - CDbl(x))
End Function
Dim seed : seed = 20261230.0
Function Dice
    seed = seed * 16807.0
    seed = seed - Int(seed / 2147483647.0) * 2147483647.0
    Dice = seed / 2147483647.0
End Function

Dim i, j, k, x, y, z, c, d, line, fso, sh, re, e1, big, lc, a1, n1
Set d = CreateObject("Scripting.Dictionary")
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
Set re = New RegExp

Title "zero with a sign"
For Each x In Array(-0.0, 0.0, -0.4, -0.5, -0.6, -0.05, -0.04, -0.005, -0.004, 0.004, -1E-300, -1.5, -2.5)
    L "z " & x, Array("CStr(x)", "x & """"", "Int(x)", "Fix(x)", "Round(x)", "Round(x, 1)", "Round(x, 2)", "Abs(x)", "Sgn(x)", "-x", "x + 0", "x * 1", "x * 0", "x / 3", "CInt(x)", "CLng(x)", "CCur(x)", "CSng(x)", "CDbl(CStr(x))", "CDbl(CDate(x))", "FormatNumber(x)", "FormatNumber(x, 0)", "FormatNumber(x, 1)", "FormatNumber(x, 2, 0, -1)", "FormatPercent(x, 0)", "FormatPercent(x)", "FormatCurrency(x)", "FormatCurrency(x, 0)", "Hex(x)", "x = 0", "Round(CSng(x))", "Fix(CSng(x))", "Round(CCur(x))", "Fix(CCur(x))", "Int(CCur(x))", "Round(CCur(x), 1)", "CDate(x)")
Next
For Each x In Array("-0", "-0.0", "-0.3", "-0.5", "-.5", "- 0", "-0e5")
    L "text " & x, Array("CDbl(x)", "CSng(x)", "CCur(x)", "Int(x)", "Fix(x)", "Round(x)", "-x", "x * 1", "Abs(x)", "FormatNumber(x)", "IsNumeric(x)")
Next
L "made", Array("0 * -1.5", "0 / -5", "-1 * 0.0", "0.0 * -1", "-(0.0)", "0.0 - 0.0", "-0.0 - 0.0", "-0.0 + -0.0", "Exp(-1000)", "Sin(-0.0)", "Atn(-0.0)", "Sqr(-0.0)", "Tan(-0.0)", "FormatNumber(CCur(-0.0004), 3)", "FormatNumber(CCur(-0.0004), 2)", "FormatPercent(-0.00001)", "FormatPercent(CCur(-0.0001), 0)", "FormatPercent(1.7E308)", "FormatNumber(1.7E308, 0) = """"", "FormatNumber(1E22)", "FormatNumber(123456789012345678.0)", "FormatNumber(0.1 + 0.2, 20)")

Title "Empty that nothing has touched yet"
For Each x In Array("-e1", "+e1", "Not e1", "Abs(e1)", "Sgn(e1)", "Int(e1)", "Fix(e1)", "Round(e1)", "Round(e1, 2)", "Hex(e1)", "Oct(e1)", "CStr(e1)", "CBool(e1)", "CByte(e1)", "CInt(e1)", "CLng(e1)", "CSng(e1)", "CDbl(e1)", "CCur(e1)", "CDate(e1)", "CDbl(CDate(e1))", "Len(e1)", "LenB(e1)", "VarType(e1)", "IsNumeric(e1)", "IsDate(e1)", "e1 + e1", "e1 - e1", "e1 * e1", "e1 & e1", "e1 And e1", "e1 Or 0", "e1 Xor True", "e1 Eqv e1", "e1 Imp e1", "e1 ^ e1", "e1 \ 1", "e1 Mod 1", "e1 / 1", "e1 + 1.5", "e1 + CByte(1)", "CByte(1) + e1", "e1 + CCur(1)", "e1 + CSng(1)", "e1 + #1/2/2000#", "e1 = 0", "e1 = """"", "e1 = False", "e1 < 1", "UCase(e1)", "Trim(e1)", "Left(e1, 1)", "InStr(e1, ""a"")", "Replace(e1, ""a"", ""b"")", "Asc(e1)", "StrReverse(e1)", "Year(e1)", "FormatNumber(e1)", "FormatDateTime(e1)", "Split(e1)")
    e1 = Empty
    line = x & "  ->  " & V(x)
    WScript.Echo line & ", and e1 is " & TypeName(e1)
Next
S "Dim q : r = Not q : r = TypeName(q)"
S "Dim q : If Not q Then r = TypeName(q)"
S "Dim q : r = -q : r = TypeName(q)"
S "Dim q : r = q And 1 : r = TypeName(q)"
S "Dim q : r = q + 1 : r = TypeName(q)"
S "Dim q : r = 1 And q : r = TypeName(q)"
S "Dim q : r = Not (q) : r = TypeName(q)"
S "Dim q : r = Not Not q : r = TypeName(q)"
S "Dim q : r = q Xor q : r = TypeName(q)"
S "Dim q : r = q Or Null : r = TypeName(q)"
S "Dim q(2) : r = Not q(1) : r = TypeName(q(1))"
S "Dim q : Set q = New Plain : r = Not q.p : r = TypeName(q.p)"
S "Dim q : LooksAt q : r = TypeName(q)"
S "Dim q : LooksAt (q) : r = TypeName(q)"
S "r = Not zq1 : r = TypeName(zq1) & zq1"
S "Dim q : q = Array(1) : r = Not q"
Sub LooksAt(p)
    Dim l : l = Not p
End Sub
S "Dim q : q = ""5"" : r = q And 1 : r = TypeName(q)"
S "Dim q : q = 1.5 : r = Not q : r = TypeName(q)"
S "Dim q : q = CByte(255) : r = q Imp Null"
S "Dim q : q = CByte(0) : r = Null Imp q"
S "Dim q : q = ""True"" : r = q Imp Null"
S "Dim q : q = ""x"" : r = q Imp Null"
S "r = -1 Imp Null"
S "r = Null Imp ""True"""

For Each k In Array("Dim q(2), i : i = 1 : r = Not q(i) : r = TypeName(q(1))", "Dim q(2) : r = Not (q(1)) : r = TypeName(q(1))", "Dim q(2) : r = q(1) And True : r = TypeName(q(1))", "Dim q(2) : r = True Or q(1) : r = TypeName(q(1))", "Dim q(2, 2) : r = Not q(1, 2) : r = TypeName(q(1, 2))", "Dim q : q = Array(Empty) : r = Not q(0) : r = TypeName(q(0))", "Dim q(2) : If Not q(1) Then r = q(1)", "Dim q(2) : If q(1) Then r = 1 Else r = TypeName(q(1))", "Dim q(2) : Do Until q(1) : r = TypeName(q(1)) : Exit Do : Loop", "Dim q : Set q = CreateObject(""Scripting.Dictionary"") : q(1) = Empty : r = Not q(1) : r = TypeName(q(1))")
    S k
Next

Title "amounts"
For Each x In Array("922337203685477.5807", "-922337203685477.5808", "922337203685477.5808", "123456789012345.6789", "0.00005", "0.00015", "0.00025", "1.00005", "1.00015", "-0.00005", "-0.00015", "1.23456789", "1E3", "&H10", " 5 ", "1,234.5", "$1.50", "(5)", "5-", "1E15", "")
    S "r = CCur(""" & x & """)"
Next
For Each x In Array("0.00005", "0.00015", "0.00025", "1.00005", "1.00015", "0.03125", "0.09375", "123456789.12345", "922337203685477.5", "922337203685478.0", "99999999999.99995", "1234567890123.45675", "-0.03125", "-1.00005")
    S "r = CCur(" & x & ")"
Next
For Each x In Array("CCur(0.5) * CCur(0.0001)", "CCur(1.5) * CCur(0.0001)", "CCur(2.5) * CCur(0.0001)", "CCur(-0.5) * CCur(0.0001)", "CCur(-1.5) * CCur(0.0001)", "CCur(3E8) * CCur(3E8)", "CCur(5E14) * 2", "2 * CCur(5E14)", "CCur(5E14) * 2.0", "CCur(5E14) * ""2""", "CCur(5E14) + CCur(5E14)", "CCur(5E14) + 5E14", "CCur(5E14) - -5E14", "CCur(""922337203685477.5807"") + 1", "CCur(""-922337203685477.5808"") - 1", "-CCur(""-922337203685477.5808"")", "Abs(CCur(""-922337203685477.5808""))", "CCur(5E14) * True", "CCur(5E14) * Empty", "CCur(1) / 3", "CCur(7) \ 2", "CCur(7) Mod 4", "CCur(2) ^ 2", "CCur(1) + CSng(0.1)", "CCur(1) * CSng(0.1)", "CCur(1) + #1/1/2000#", "CCur(1) & """"", "CCur(1) = ""1""", "CCur(1.5) > 1")
    T x
Next
For i = 1 To 60
    x = CCur((Dice - 0.5) * Array(1, 100, 1E5, 1E8, 1E11, 1E14)(i Mod 6)) : y = CCur((Dice - 0.5) * Array(1, 3, 10, 100, 1E4, 1E7, 1E9)(i Mod 7)) : k = Int(Dice * 200) - 100
    L "c" & i, Array("x", "y", "x + y", "x - y", "x * y", "x / y", "x * k", "k * x", "x * 1.1", "x + 0.00005", "x = y", "CDbl(x)", "CSng(x)", "CStr(x)", "Round(x, 2)", "Round(x)", "Int(x)", "Fix(x)", "-x", "Abs(x)", "FormatNumber(x)", "FormatCurrency(x, 3)", "x ^ 2", "x + CSng(0.1)", "x + ""1.5""", "x * ""2""")
Next

Title "to the last bit"
For i = 1 To 120
    x = (Dice - 0.4) * Array(1, 7, 100, 1E5, 1E-3)(i Mod 5) : y = (Dice - 0.5) * 20 : z = Int(Dice * 20) - 10
    line = "b" & i & "  ->  " & Bits(x)
    For Each k In Array("Sin(x)", "Cos(x)", "Tan(x)", "Atn(x)", "Exp(y)", "Log(Abs(x))", "Sqr(Abs(x))", "Abs(x) ^ y", "x ^ z", "1.0001 ^ (x * 100)", "x / 3", "x * 0.1", "Round(x, 3)", "Round(y, 1)", "Round(x * 1000, 2)", "CDbl(CSng(x))", "x + y", "CDbl(CDate(x))", "CDbl(CStr(x))", "Exp(Log(Abs(x)))")
        line = line & " | " & Bits(Eval(k))
    Next
    WScript.Echo line
Next
For i = 0 To 23
    line = "round " & i & "  ->  "
    For j = 1 To 12
        x = (Dice - 0.5) * 10 ^ (j - 3)
        line = line & V("Round(x, i)") & " | "
    Next
    WScript.Echo line
Next
For j = 0 To 4
    line = "halves " & j & "  ->  "
    For i = 1 To 60
        line = line & Round(i * 5 / 10 ^ (j + 1), j) & " " & Round(-i - 5 / 10 ^ (j + 1), j) & " "
    Next
    WScript.Echo line
Next
j = 0 : k = 0
For i = 0 To 86399 Step 7
    If CDbl(TimeSerial(i \ 3600, (i \ 60) Mod 60, i Mod 60)) <> i / 86400 Then j = j + 1
    If CDbl(DateSerial(2020, 3, 4) + TimeSerial(i \ 3600, (i \ 60) Mod 60, i Mod 60)) <> 43894 + i / 86400 Then k = k + 1
Next
WScript.Echo "times that are not n / 86400: " & j & ", " & k
j = 0 : k = 0
For i = 0 To 86399 Step 11
    x = CDate(43894 + i / 86400)
    If Hour(x) * 3600 + Minute(x) * 60 + Second(x) <> i Then j = j + 1
    If CDate(CStr(x)) <> x Then k = k + 1
Next
WScript.Echo "seconds lost: " & j & ", text and back: " & k
S "r = """" : For k = 0 To 1 Step 0.1 : r = r & k & "" "" : Next : r = r & k"
S "r = """" : For k = 0 To 1 Step 0.25 : r = r & k & "" "" : Next : r = r & k & TypeName(k)"
S "r = """" : For k = CByte(250) To 255 : r = r & k & TypeName(k) : Next : r = r & k & TypeName(k)"
S "r = """" : For k = 32766 To 32768 : r = r & k & TypeName(k) & "" "" : Next : r = r & k & TypeName(k)"
S "r = """" : For k = #1/30/2020# To #2/2/2020# : r = r & k & TypeName(k) & "" "" : Next"
S "r = """" : For k = CCur(1) To 2 Step CCur(0.3) : r = r & k & TypeName(k) & "" "" : Next"
S "r = """" : For k = ""1"" To ""3"" : r = r & k & TypeName(k) & "" "" : Next"
S "r = """" : For k = 1 To 2 Step ""0.5"" : r = r & k & TypeName(k) & "" "" : Next"
S "r = """" : For k = True To 1 : r = r & k & TypeName(k) & "" "" : Next"
S "r = """" : For k = 3 To 1 Step -0.5 : r = r & k & "" "" : Next : r = r & k"
For Each x In Array("CByte(1) To CByte(3) Step CByte(1)", "CByte(254) To CByte(255) Step CByte(1)", "1 To 2.5", "1 To CSng(2)", "CSng(1) To 70000 Step 50000", "CLng(1) To CSng(2)", "1 To CCur(2)", "1 To #1/2/1900#", "Empty To 1", "CByte(1) To 2.5", "1 To ""2""", "CCur(1) To 2.5 Step 0.5", "1.5 To CCur(3)", "#1/1/2020# To 43832", "#1/1/2020# To #1/2/2020# Step 0.5", "1 To True Step -1", "1 To 2 Step CLng(1)", "1 To 2 Step 1.0", "True To False", "0 To 1 Step 0.5", """a"" To 2", "1 To Null", "1 To 2 Step Null", "Null To 2", "1 To 0", "5 To 1 Step -2", "1 To 3 Step 0 : Exit For")
    S "r = """" : For k = " & x & " : r = r & k & TypeName(k) & "" "" : Next : r = r & k & TypeName(k)"
Next
OnPurpose "r = """" : For k = 2147483646 To 2147483647 : r = r & k & TypeName(k) & "" "" : Next : r = r & k & TypeName(k)"

Title "dates"
For Each k In Array("yyyy", "q", "m", "ww", "w", "d", "y", "h", "n", "s")
    line = "add " & k & "  ->  "
    For Each z In Array(1.5, -1.5, 1.9999, -0.5, 0.5, 2.5, "1.7", 1E9, -1E9, True, Empty)
        line = line & V("DateAdd(k, z, #3/31/2020 10:20:30#)") & " | "
    Next
    WScript.Echo line
Next
For Each x In Array("DateValue(5)", "DateValue(43831.5)", "DateValue(Now) = Date", "DateValue(#3/4/2020 1:00#)", "DateValue(""13:05"")", "DateValue(""3/4/2020 13:05"")", "DateValue(True)", "DateValue(Empty)", "DateValue(Null)", "DateValue("""")", "DateValue(""5"")", "DateValue(""5.5"")", "TimeValue(0.5)", "TimeValue(#3/4/2020 1:00#)", "TimeValue(""3/4/2020 13:05"")", "TimeValue(""3/4/2020"")", "TimeValue(5)", "TimeValue(""5"")", "TimeValue(Empty)", "TimeValue(-1.25)", _
    "CDate(20200203)", "CDate(1E10)", "CDate(""1E5"")", "CDate(""43894.5"")", "CDate(""-1"")", "CDate(2958465)", "CDate(2958466)", "CDate(-657434)", "CDate(-657435)", "CDate(True)", "CDate(Empty)", "CDate(CCur(1.5))", "CDate(""1/1/10000"")", "Year(""5"")", "Year(5)", "Month(""x"")", "Day(20200203)", "Hour(0.99999999)", "Second(0.999999)", "Weekday(""5"")", _
    "TimeSerial(-1, 0, 0)", "TimeSerial(-25, 0, 0)", "TimeSerial(25, 0, 0)", "TimeSerial(0, 0, -1)", "TimeSerial(0, -90, 0)", "TimeSerial(1, -61, 0)", "CDbl(TimeSerial(-25, 0, 0))", "CDbl(TimeSerial(0, 0, 100000))", "TimeSerial(0, 0, 32767)", "TimeSerial(0, 0, 32768)", "TimeSerial(1.5, 0, 0)", "TimeSerial(2.5, 0, 0)", _
    "DateSerial(2020, 1, 1.5)", "DateSerial(2020, 1, -500)", "DateSerial(99, 1, 1)", "DateSerial(29, 1, 1)", "DateSerial(49, 1, 1)", "DateSerial(50, 1, 1)", "DateSerial(100, 1, 1)", "DateSerial(0, 1, 1)", "DateSerial(-1, 1, 1)", "DateSerial(9999, 12, 31)", "DateSerial(9999, 12, 32)", "DateSerial(10000, 1, 1)", _
    "DateDiff(""n"", #1/1/1000#, #1/1/9999#)", "DateDiff(""h"", #1/1/1000#, #1/1/9999#)", "DateDiff(""s"", #1/1/1900#, #1/1/2100#)", "DateDiff(""s"", #1/1/2100#, #1/1/1900#)", "DateDiff(""x"", 1, 2)", "DateDiff(""d"", ""1/1/2020"", ""1/3/2020"")", "DateDiff(""d"", ""5"", 7)", "DateAdd(""x"", 1, 2)", "DateAdd(""d"", 1, ""5"")", "DateAdd(""d"", 1, ""1/1/2020"")", "DateAdd(""D"", 1, #1/1/2020#)", "DatePart(""D"", #1/2/2020#)", "DatePart(""ww"", ""5"")", _
    "#1/1/2020# + 1", "#1/1/2020# - #1/1/2019#", "#1/1/2020# + #1/1/2019#", "#1/1/2020# * 2", "-#1/1/2020#", "#1/1/2020# & """"", "#1/1/2020# = ""1/1/2020""", "#1/1/2020# > 5", "Int(#1/1/2020 12:00#)", "Fix(#1/1/2020 12:00#)", "Round(#1/1/2020 12:00#)", "Abs(#1/1/1800#)", "CLng(#1/1/2020 12:00#)", "CInt(#1/1/1970#)", "#12/31/9999# + 1", "Hex(#1/1/2020#)", _
    "-#12/31/9999#", "#12/31/9999# * 1", "#1/1/100# - 1", "#12/31/9999# + #12/31/9999#", "#1/1/2020# - 1E6", "Abs(-#12/31/1700#)", "CDate(#12/31/9999# + 0.5)", "#1/1/2020# + ""1""", "#1/1/2020# + CCur(1)", "#1/1/2020# + CSng(1)", "#1/1/2020# / 2", "#1/1/2020# \ 2", "#1/1/2020# & 1", "#1/1/2020# = ""43831""", "#1/1/2020# < ""a""", """1/1/2020"" = #1/1/2020#", "DateSerial(-50, 1, 1)", "DateSerial(-100, 1, 1)", "DateSerial(-1900, 1, 1)", "DateSerial(-1901, 1, 1)", "DateSerial(1, -24, 1)", _
    "TimeValue(0.75)", "TimeValue(5.5)", "TimeValue(12.3)", "TimeValue(25.5)", "TimeValue(CCur(0.5))", "DateValue(0.5)", "DateValue(1.5)", "TimeValue(1E3)", "TimeValue(""0.5"")", "IsDate(0.5)", "IsDate(""0.5"")", "IsDate(5)", "CDate(0.5)", "CDate(""0.5"")")
    T x
Next
' Every way to number weeks, for the days around New Year in the 28 years after which
' the calendar repeats. The last two years are there for 1900 and 2100.
For i = 0 To 7
    For j = 0 To 3
        For k = 0 To 29
            y = 2000 + k : If k = 28 Then y = 1899
            If k = 29 Then y = 2099
            line = ""
            For z = 22 To 42
                line = line & Right("0" & DatePart("ww", DateSerial(y, 12, z), i, j), 2)
            Next
            If k Mod 2 = 0 Then c = "weeks " & i & j & " " & y & " " & line Else WScript.Echo c & " " & y & " " & line
        Next
    Next
Next

Title "which characters are the same"
' For every character: is it found when a letter, a digit or a pair of letters is asked for?
big = Array("0","1","2","3","4","5","6","7","8","9","a","b","c","d","e","f","g","h","i","j","k","l","m","n","o","p","q","r","s","t","u","v","w","x","y","z","ae","oe","ss","th","ij","ff","fi","fl","ffi","ffl","st","dz","lj","nj","ts","tm","sm","no","tel","cm","km","mm","1/2","1/4","3/4"," ","-","'",".","-","""","(1)","1.","ii","iii","iv","vi","ix","cc","sz","ts","aa","ao","au","av","ay","oo","vy","ng","hv","oi","tz","nm","us","'n")
Dim ranges : ranges = Array(Array(0, 31), Array(127, 1535), Array(4256, 4351), Array(7424, 8591), Array(9312, 9471), Array(11360, 11391), Array(12288, 12543), Array(12800, 13311), Array(42752, 43007), Array(64256, 64335), Array(65024, 65535))
For Each c In ranges
    For i = c(0) To c(1) Step 32
        line = "" : z = ""
        For j = i To i + 31
            x = ChrW(j - 65536 * Abs(j > 32767))
            If InStr(1, "z" & x & "z", "zz", 1) = 0 Then
                For Each k In big
                    If InStr(1, x, k, 1) > 0 Then line = line & Hex(j) & "=" & k & " "
                Next
            Else
                z = z & Hex(j) & " "
            End If
        Next
        If line & z <> "" Then WScript.Echo "in text " & Hex(i) & ": " & line & "| nothing: " & z
    Next
Next
' And which single characters differ from their capitals or small letters.
For i = 0 To 65535 Step 64
    line = "" : z = ""
    For j = i To i + 63
        x = ChrW(j - 65536 * Abs(j > 32767))
        If UCase(x) <> x Then line = line & Hex(j) & ">" & Hex(AscW(UCase(x))) & " "
        If LCase(x) <> x Then z = z & Hex(j) & ">" & Hex(AscW(LCase(x))) & " "
    Next
    If line & z <> "" Then WScript.Echo "case " & Hex(i) & ": " & line & "| " & z
Next
' Regular expressions, over all of them at once.
big = ""
For i = 0 To 65535 Step 256
    line = ""
    For j = i To i + 255
        If j < 55296 Or j > 57343 Then line = line & ChrW(j - 65536 * Abs(j > 32767))
    Next
    big = big & line
Next
For Each x In Array(".", "\s", "\S", "\w", "\W", "\d", "\D", "[^a]", "[a-z]", "[A-Z]", "[^a-z]", "k", "S", "\u00e9", "\u0131", "\u0130", "\u03c3", "\u00b5", "\u01c5", "\u00df", "\u1e9e", "\u00ff", "[\u00e0-\u00ff]")
    re.Global = True : re.Pattern = x
    For Each k In Array(False, True)
        re.IgnoreCase = k
        y = re.Replace(big, "") : line = ""
        If Len(big) - Len(y) < 1000 Then
            For Each z In re.Execute(big)
                line = line & Hex(AscW(z.Value)) & " "
            Next
        Else
            line = "all but "
            For i = 1 To Len(y)
                If i < 1000 Then line = line & Hex(AscW(Mid(y, i, 1))) & " "
            Next
        End If
        WScript.Echo "pattern " & x & " " & CInt(k) & ": " & line
    Next
Next
re.IgnoreCase = False : re.MultiLine = True
For Each x In Array("^.", ".$", "^", "$", "\b")
    re.Pattern = x
    L "lines " & x, Array("re.Replace(""a"" & vbCr & ""b"" & vbLf & ""c"" & vbCrLf & ""d"" & ChrW(133) & ""e"" & ChrW(8232) & ""f"" & ChrW(8233) & ""g"" & vbVerticalTab & ""h"" & vbFormFeed & ""i"" & vbLf, ""#"")")
Next
re.MultiLine = False
line = "" : z = "" : c = "" : y = ""
For i = 0 To 65535
    x = ChrW(i - 65536 * Abs(i > 32767))
    If Trim(x) = "" Then line = line & Hex(i) & " "
    If IsNumeric(x) Then z = z & Hex(i) & " "
    If IsNumeric("1" & x) And Not IsNumeric(x) Then c = c & Hex(i) & " "
    If IsNumeric(x & "1") And Not IsNumeric(x) Then y = y & Hex(i) & " "
Next
WScript.Echo "trimmed away: " & line
WScript.Echo "a number: " & z
WScript.Echo "a number after 1: " & c
WScript.Echo "a number before 1: " & y
For Each x In Array(Array("stra" & ChrW(223) & "e", "SS"), Array("stra" & ChrW(223) & "e", "SE"), Array("strasse", ChrW(223)), Array("stra" & ChrW(223) & "ess", "s"), Array("c" & ChrW(230) & "sar", "AE"), Array("caesar", ChrW(198)), Array("cafe" & ChrW(769) & "x", ChrW(233)), Array("caf" & ChrW(233) & "x", "e" & ChrW(769)), Array("cafe" & ChrW(769) & "x", "e"), Array("a" & Chr(0) & "b", "AB"), Array("a" & Chr(1) & "b", "AB"), Array("ab", "A" & Chr(1) & "B"), Array("a" & ChrW(173) & "b", "AB"), Array("a-b", "AB"), Array("co-op", "coop"), Array(ChrW(65313) & "b", "aB"), Array(ChrW(12354) & "b", ChrW(12450) & "B"), Array("x" & ChrW(64257) & "y", "FI"), Array("I" & ChrW(304) & ChrW(305) & "i", "i"), Array(ChrW(931) & ChrW(963) & ChrW(962), ChrW(963)), Array("m" & ChrW(181) & ChrW(956), ChrW(924)), Array(ChrW(8203) & "a", "a"), Array("a b", "a" & ChrW(160) & "b"), Array("a" & vbTab & "b", "A" & vbTab & "B"), Array("A" & vbCrLf & "b", "a" & vbCrLf))
    y = x(1) : z = x(0) : x = z                                  ' x = x(0) is too much for VBScript
    L "find " & Show(x) & " " & Show(y), Array("InStr(1, x, y, 1)", "InStr(1, x, y, 0)", "InStrRev(x, y, -1, 1)", "Replace(x, y, ""#"", 1, -1, 1)", "Join(Split(x, y, -1, 1), ""|"")", "Join(Filter(Array(x, y), y, True, 1), ""|"")", "StrComp(x, y, 1)", "StrComp(x, y, 0)", "InStr(2, x, y, 1)")
Next
For Each lc In Array(1041, 1049, 1045, 1032, 1037, 1025, 1055, 1054, 1066, 2052, 1033)
    k = SetLocale(lc)
    line = "" : z = ""
    For i = 128 To 255
        line = line & Hex(AscW(Chr(i))) & " "
    Next
    WScript.Echo "Chr " & lc & ": " & line
    For Each x In Array(8364, 322, 233, 1078, 947, 1488, 1575, 286, 304, 305, 3585, 20013, 12354, 65383, 8220, 8211, 339, 160, 128, 145, 9786, -10179)
        z = z & Asc(ChrW(x)) & " "
    Next
    WScript.Echo "Asc " & lc & ": " & z
    L "case " & lc, Array("UCase(""i"" & ChrW(305) & ChrW(223) & ChrW(962))", "LCase(""I"" & ChrW(304) & ChrW(931))", "StrComp(""i"", ""I"", 1)", "InStr(1, ""I"", ""i"", 1)", "Chr(33440)", "Chr(-32096)", "Chr(300)", "Chr(-1)", "String(2, 130)", "String(2, 321)", "Asc(Chr(200))", "InStr(1, ChrW(223), ""SS"", 1)", "InStr(1, ChrW(230), ""AE"", 1)", "InStr(1, ChrW(339), ""oe"", 1)", "InStr(1, ChrW(254), ""TH"", 1)", "InStr(1, ChrW(233), ChrW(201), 1)", "InStr(1, ChrW(65313), ""a"", 1)", "InStr(1, ChrW(12354), ChrW(12450), 1)", "StrComp(ChrW(223), ""SS"", 1)", "Replace(ChrW(223), ""SS"", ""x"", 1, -1, 1)")
Next
k = SetLocale(0)
T "Asc(ChrW(55357) & ChrW(56842))"
T "AscW(ChrW(55357) & ChrW(56842))"
T "Len(ChrW(55357) & ChrW(56842))"
OnPurpose "r = StrReverse(""a"" & ChrW(55357) & ChrW(56842))"
T "UCase(ChrW(329) & ChrW(496) & ChrW(912))"
T "Escape(ChrW(255) & ChrW(256) & ""+@*_-./ a"" & ChrW(0))"
T "Unescape(""%u20AC%e9%zz%u12%"")"
T "Trim("" "" & vbTab & "" a "" & ChrW(160) & "" "")"

Title "arrays"
S "Dim t1(2) : t1 = 5 : r = t1"
S "Dim t1(2) : t1 = Array(1, 2) : r = t1"
OnPurpose "Dim t1() : t1 = 5 : r = t1"
OnPurpose "Dim t1() : t1 = Array(1, 2) : r = t1"
OnPurpose "Dim t1() : t1 = Split(""a b"") : r = t1"
OnPurpose "Dim t1() : ReDim t1(2) : t1 = Array(7) : r = t1"
S "Dim t1 : ReDim t1(2) : t1 = 5 : r = t1"
S "Dim t1 : t1 = Array(1, 2) : t1 = 5 : r = t1"
S "Dim t1(2) : Set t1 = d : r = TypeName(t1)"
OnPurpose "Dim t1() : Set t1 = d : r = TypeName(t1)"
S "Dim t1(2) : Erase t1 : t1 = 5 : r = t1"
S "Dim t1(2), t2(2) : t1(0) = 1 : t2 = t1 : r = t2"
S "Dim t1(2) : t1 = Empty : r = TypeName(t1)"
S "ReDim t2(-1) : r = UBound(t2)"
S "ReDim t2(-2) : r = UBound(t2)"
S "ReDim t2(2, 3) : ReDim Preserve t2(3, 3) : r = UBound(t2, 1)"
S "ReDim t2(2, 3) : t2(1, 1) = 5 : ReDim Preserve t2(2, 5) : r = t2(1, 1) & UBound(t2, 2)"
S "ReDim t2(2, 3) : ReDim Preserve t2(5) : r = UBound(t2)"
S "ReDim t2(3) : t2(1) = 4 : ReDim Preserve t2(1) : ReDim Preserve t2(3) : r = t2"
S "ReDim t2(3) : Erase t2 : r = UBound(t2)"
S "ReDim t2(3) : Erase t2 : r = IsArray(t2) & TypeName(t2)"
S "ReDim t2(3) : Erase t2 : ReDim Preserve t2(1) : r = UBound(t2)"
S "ReDim t2(1.5) : r = UBound(t2)"
S "ReDim t2(""2"") : r = UBound(t2)"
S "Dim t2 : t2 = 5 : ReDim t2(1) : r = UBound(t2)"
OnPurpose "Dim t2 : t2 = 5 : ReDim Preserve t2(1) : r = UBound(t2)"
S "Dim t2(3) : ReDim t2(5)"
S "Dim t2 : t2 = 5 : Erase t2 : r = t2"
S "Dim t2 : Erase t2"
S "Dim t2(1, 1) : t2(0, 1) = ""a"" : t2(1, 0) = ""b"" : r = """" : For Each k In t2 : r = r & ""["" & k & ""]"" : Next"
S "Dim t2(1) : r = t2(2)"
S "Dim t2(1) : r = t2(-1)"
S "Dim t2(1) : r = t2(0, 0)"
OnPurpose "Dim t2(1) : r = t2()"
S "Dim t2(1) : t2(""x"") = 1"
S "Dim t2(1) : t2(1.5) = 1 : r = t2"
S "r = UBound(Split("""")) & LBound(Split(""a""))"
S "r = Array()"
S "r = Array(, 1)"
S "r = Array(Empty, Null, Nothing)(1)"
S "Dim t2 : t2 = Array(1, 2, 3) : ChangeFirst t2 : r = t2"
S "Dim t2 : t2 = Array(1, 2, 3) : ChangeFirst (t2) : r = t2"
S "Dim t2(2) : ReplaceIt t2 : r = TypeName(t2)"
S "Dim t2 : t2 = Array(1, 2, 3) : ReplaceIt t2 : r = TypeName(t2)"
Sub ChangeFirst(a)
    a(0) = 99
End Sub
Sub ReplaceIt(a)
    a = 5
End Sub

Title "mistakes, by number"
For Each k In Array("x = ", "x = (1", "x = 1)", "x = 1 +* 2", "x = #13/13/2020#", "x = 1e", "x = 12abc", "If x Then : Else : End If", "If x Then y = 1 End If", "If x Then y = 1 Else y = 2 End If", "Const zq2 = -1", "Const zq4 = 1 : Const zq4 = 2", "Sub zq6 : End Sub : Sub zq6 : End Sub", "Call x + 1", "Erase", "zs (1), 2", "zs (1, 2), 3", "Default x", "x = Not", "x = 5 And", "x = 5 Mod", "Set x =", "Set x", "Set 5 = Nothing", "x = ""abc", "x = @", "x = &HZ", "x = &H", "x = &O8", "x = 1.2.3", "x = .5", "x = 5.", "x = 1.e2", "Dim 5", "Dim a,", "Dim x()()", "Dim x(1)(2)", "ReDim x", "ReDim Preserve", "ReDim x(1, )", _
    "If x", "End If", "Next", "Next i", "For i = 1", "For 5 = 1 To 2 : Next", "For x.y = 1 To 2 : Next", "For x(1) = 1 To 2 : Next", "Do", "Loop", "Do While 1 : Loop Until 1", "While x", "Wend", "Select Case x", "Select Case x : y = 1 : End Select", "Select Case x : Case : End Select", "Case 1", "Sub", "End Sub", "Function zf(", "Function zf(a b)", "Sub zs(ByRef)", "Sub zs(Optional a) : End Sub", "Sub zs(a()) : End Sub", "Sub zs(a, a) : End Sub", "Sub zs(zs) : End Sub", "Sub zs : Sub zt : End Sub : End Sub", "Sub zs : Exit Function : End Sub", "Function zf : Exit Sub : End Function", "Do : Exit For : Loop", "For i = 1 To 2 : Exit Do : Next", "Exit Do", "Exit For", "Exit Sub", "Exit Property", "Exit", _
    "Class zc : Public Default a : End Class", "Class zc : Sub Class_Initialize(a) : End Sub : End Class", "Class zc : Property Get P : End Property : Property Get P : End Property : End Class", "Class zc : Property Let P : End Property : End Class", "Class zc : Public Default Sub A : End Sub : Public Default Sub B : End Sub : End Class", "Class zc : Private Default Sub A : End Sub : End Class", "Class zc : Sub A : End Sub : Dim A : End Class", "Class zc : Class zd : End Class : End Class", "Class zc : x = 1 : End Class", "Class zc : Dim x : x = 1 : End Class", "Class zc : Dim a(2), b() : End Class", "Class zc : Dim zc : End Class", "Sub zs : Class zc : End Class : End Sub", _
    "x.", "x..y", ".x = 1", "x = y z", "x y z", "x, y", "x 1 2", "x ,1", "goto x", "GoSub x", "x:", "On Error Goto 5", "On Error Goto x", "On Resume Next", "On Error Resume", "Option Foo", "With x", "Class", "Class 5 : End Class", "Property Get P", "Me = 5", "Set Me = x", "x = Me", "x = New", "x = New 5", "Set x = New 5", "Rem x : y = ", "x = 5 ' y", "x = ""a"" ""b""", "x = a!b", "x = [a", "x = [a b]", "[a b] = 5 : r = [a b]", "For Each x", "For Each x In", "For Each 5 In x", "a(1 = 2", "ElseIf x Then", "Else", "x = 5 :: y = 6", "x = 1 To 2", "x = Is", "x = y Is", "x Is y", "x And y", "x + 1", "1 + 1", """a""", "5", "-x", "(x)", "(x) = 5", "x() = 5", "x.y.z = 5", "x == 1", "x = 1 = 1", "x = 1 < 2 < 3", "x => 1", "x = 1 =< 2", "x = 1 >< 2", "x = 5 _", "x = 5 _ y", "x = {", "x = 5;", "x = 5 # 6", "x += 1", "x++", "x = y ? 1 : 2", "x = 'a'", "x = 0x10", _
    "Property = 5", "Explicit = 5", "Step = 5", "Error = 5", "Default = 5", "Erase = 5", "Preserve = 5", "Public = 5", "Next = 5", "Loop = 5", "True = 5", "Nothing = 5", "Empty = 5", "Null = 5", "Class = 5", "Err = 5", "Set Err = Nothing", "Now = 5", "Len = 5", "Dim Len : Len = 5 : r = Len", "Dim Err", "Sub Len : End Sub", "x.Next = 5", "x.If", "x.Class.End", "x.5", "x. y", "x .y", "x = 1 .y")
    S k
Next
For Each k In Array("x = 1 : Option Explicit", "If x Then Else", "If x Then Else y = 1", "Const zq2 = x", "Const zq2b = 1 + 1", "Const zq2c = (1)", "Const zq2d = Not True", "Dim zq3 : Dim zq3", "Dim zq3, zq3", "Class zq5 : End Class : Class zq5 : End Class", "Dim zq7 : Sub zq7 : End Sub", "Class zq8 : End Class : Dim zq8", "Call 5", "Call ""a""", "Erase x, y", "zs(1, 2)", "Dim x(-1)", "Dim x(-2)", "Dim x(y)", "Dim x(1 + 1)",  _
    "For i = 1 To 2 : Next i", "Select Case x : Case 1 To 2 : End Select", "Select Case x : Case Is > 1 : End Select", "Select Case x : Case Else : Case 1 : End Select", "Function zf : Dim zf : End Function", "Sub zs : Private x : End Sub", "Class zc : Function Class_Terminate : End Function : End Class", "Class zc : Property Get P(a) : End Property : Property Let P(b) : End Property : End Class",  _
    "Class zc : Const x = 1 : End Class", "New x", "Let x = 5", "As = 5", "Type = 5", "Byte = 5", "Get = 5", "vbCr = 5", "Const vbCr = 5")
    OnPurpose k
Next

Title "scopes of Execute"
S "Const zz1 = 5 : r = zz1"
S "r = zz1"
T "zz1"
On Error Resume Next
WScript.Echo "script level: " & zz1
WScript.Echo "error " & Err.Number : Err.Clear
On Error GoTo 0
S "Const zz1 = 6 : r = zz1"
S "zz1 = 7 : r = zz1"
S "Dim zz1 : zz1 = 8 : r = zz1"
S "Dim zz1 : r = TypeName(zz1)"
S "Dim zz2 : zz2 = 1 : r = zz2"
S "r = zz2"
S "zz3 = 1 : r = zz3"
S "r = zz3"
S "Function zz4 : zz4 = 4 : End Function : r = zz4"
S "r = zz4"
S "r = zz4()"
S "Function Outer : Outer = ""local"" : End Function : r = Outer() & Outer"
S "r = Outer()"
WScript.Echo "after that: " & Outer() & UseOuter()
S "Function Outer : Outer = ""local"" : End Function : r = UseOuter()"
S "Execute ""Function Outer : Outer = """"inner"""" : End Function"" : r = Outer()"
S "ExecuteGlobal ""Function zz5 : zz5 = 5 : End Function"" : r = zz5()"
S "r = zz5()"
S "ExecuteGlobal ""Function Outer : Outer = """"replaced"""" : End Function"" : r = Outer()"
WScript.Echo "after ExecuteGlobal: " & Outer() & UseOuter()
S "ExecuteGlobal ""Const zz6 = 6"" : r = zz6"
S "r = zz6"
S "ExecuteGlobal ""Dim zz7 : zz7 = 7"" : r = zz7"
S "r = zz7"
S "Class zz8 : Public p : End Class : Dim o : Set o = New zz8 : r = TypeName(o)"
OnPurpose "Dim o : Set o = New zz8 : r = TypeName(o)"
S "Class zz8 : Public p : End Class"
S "Dim x : x = 5 : Execute ""x = 6"" : r = x"
S "Dim x : x = 5 : ExecuteGlobal ""x = 6"" : r = x"
S "r = Eval(""zz1 + 1"")"
S "Sub zz9 : r = 9 : End Sub : zz9"
S "Sub zz9 : k = 9 : End Sub : zz9 : r = k"
S "Set r = GetRef(""Outer"")"
OnPurpose "Function zza : zza = 1 : End Function : Dim g : Set g = GetRef(""zza"") : r = g()"
S "Dim Outer : Outer = 3 : r = Outer"
S "Outer = 3"
S "Execute ""Option Explicit"" : zzb = 1 : r = zzb"
S "For zzc = 1 To 2 : Next : r = zzc"
S "r = zzc"
S "For Each zzd In Array(1, 2) : r = zzd : Next"
S "r = TypeName(zzd)"
S "Set zze = d : r = TypeName(zze)"
S "r = TypeName(zze)"
S "ReDim zzf(2) : r = UBound(zzf)"
S "r = TypeName(zzf)"
Function Outer
    Outer = "global"
End Function
Function UseOuter
    UseOuter = "(" & Outer & ")"
End Function

Title "what a Sub does to its arguments"
Sub Inc(x)
    x = x + 1
End Sub
Sub IncCopy(ByVal x)
    x = x + 1
End Sub
Sub IncTwice(x)
    Inc x
    Inc x
End Sub
Sub First(a)
    a(0) = "set"
End Sub
Sub FirstCopy(ByVal a)
    a(0) = "set"
End Sub
Sub Grow(a)
    ReDim Preserve a(4)
    a(4) = "new"
End Sub
Sub Other(a)
    a = "other"
End Sub
Sub Make(o)
    Set o = New Plain
    o.p = "made"
End Sub
Function TwoLists
    TwoLists = Array(1, Array(2, 3))
End Function
Class Holding
    Public n
    Public any
    Public list(2)
    Public free()
    Private own
    Public Sub PrivateField
        own = 1 : Inc own : n = own
    End Sub
    Public Sub PublicField
        n = 1 : Inc n
    End Sub
    Public Sub ThroughMe
        n = 1 : Inc Me.n
    End Sub
    Public Sub Element
        list(1) = 1 : Inc list(1)
    End Sub
    Public Sub Growing
        ReDim free(1) : free(0) = "a" : Grow free
    End Sub
    Public Sub Resize(k)
        ReDim Preserve free(k)
    End Sub
    Public Function Size
        Size = UBound(free)
    End Function
    Public Property Get Copy
        Copy = list
    End Property
End Class
For Each k In Array("Inc h.n : r = h.n", "Inc (h.n) : r = h.n", "Call Inc(h.n) : r = h.n", "h.list(1) = 1 : Inc h.list(1) : r = h.list(1)", "h.PrivateField : r = h.n", "h.PublicField : r = h.n", "h.ThroughMe : r = h.n", "h.Element : r = h.list(1)", "h.Growing : r = h.Size", "h.Resize 3 : r = h.Size", "r = h.Size", "h.any = Array(1, 2) : h.any(0) = 9 : r = h.any", "h.any = Array(1, 2) : First h.any : r = h.any", "First h.list : r = h.list", "Grow h.list : r = h.list", "Other h.any : r = h.any", "Other h.list : r = h.list", "r = h.Copy : r(1) = 5 : r = h.list", "h.Copy(1) = 5 : r = h.list(1)", "h.list = Array(1) : r = h.list", "h.any = h.list : h.any(0) = 1 : r = h.list", "Erase h.list : r = h.list", "Erase h.any : r = h.any", "With h : .n = 5 : Inc .n : r = .n : End With", "With h : .list(1) = 5 : Inc .list(1) : r = .list(1) : End With", "r = h.list(5)", "h.list(5) = 1", "r = h.list(""1"")", "r = h.n(1)", "h.n(1) = 5", "r = UBound(h.list)", "For Each r In h.list : Next : r = 1", "Make h.any : r = TypeName(h.any)", "Set h.any = h : Inc h.any.n : r = h.n", "Set h.any = h : r = h.any.any.any.n")
    S "Dim h : Set h = New Holding : h.n = 1 : " & k
Next
For Each k In Array("h.list(1) = 3 : r = h.Copy(1)", "h.free = Array(1, 2) : r = h.free", "ReDim h.free(3) : r = h.Size")
    OnPurpose "Dim h : Set h = New Holding : h.n = 1 : " & k
Next
For Each k In Array("Dim a(2) : a(1) = 1 : Inc a(1) : r = a(1)", "Dim a : a = Array(1, 2) : First a : r = a", "Dim a(1) : First a : r = a", "Dim a : a = Array(1, 2) : FirstCopy a : r = a", "Dim a(1) : FirstCopy a : r = a", "Dim a : a = Array(1, 2) : First (a) : r = a", "Dim a : a = Array(1, 2) : Grow a : r = a", "ReDim a(1) : Grow a : r = a", "Dim a() : ReDim a(1) : Grow a : r = a", "Dim a() : Grow a : r = a", "Dim a(1) : Grow a : r = a", "Dim a(1) : Other a : r = a", "Dim a : a = Array(1, 2) : Other a : r = a", "Dim a : a = TwoLists : First a(1) : r = a", "Dim a : a = TwoLists : Grow a(1) : r = a", "Dim a : a = TwoLists : Inc a(1)(0) : r = a", "Dim a, b : a = TwoLists : b = a(1) : b(0) = 9 : r = a", "Dim a, b : a = TwoLists : b = a : b(1)(0) = 9 : r = a", _
    "r = TwoLists()(1)(0)", "r = TwoLists(0)", "r = TwoLists()(0)", "TwoLists()(0) = 5", "Dim d : Set d = CreateObject(""Scripting.Dictionary"") : d(""k"") = 1 : Inc d(""k"") : r = d(""k"")", "Dim d : Set d = CreateObject(""Scripting.Dictionary"") : d(""k"") = Array(1, 2) : d(""k"")(0) = 9 : r = d(""k"")", "Dim d : Set d = CreateObject(""Scripting.Dictionary"") : d(""k"") = Array(1, 2) : First d(""k"") : r = d(""k"")", "Dim a : a = 1 : IncCopy a : r = a", "Dim a : a = 1 : Call Inc(a) : r = a", "Dim a : a = 1 : Inc(a) : r = a", "Dim a : a = 1 : Call Inc((a)) : r = a", "Dim a : a = 1 : Inc a + 0 : r = a", "Dim a : a = 1 : IncTwice a : r = a", "Dim a : Make a : r = a.p", "Dim a : a = 5 : Make a : r = TypeName(a)", "Dim a : Set a = New Plain : Other a : r = TypeName(a)", "Const c9 = 1 : Inc c9 : r = c9", "Inc 5 : r = 1", "Dim i : r = """" : For i = 1 To 5 : Inc i : r = r & i : Next", "Dim a : a = 1 : Execute ""Inc a"" : r = a", "Dim a, g : a = 1 : Set g = GetRef(""Inc"") : g a : r = a", "Dim a, g : a = 1 : Set g = GetRef(""Inc"") : Call g(a) : r = a", "Dim a, b : a = 1 : b = a : Inc b : r = a & b", "Inc : r = 1", "Inc 1, 2 : r = 1", "Dim a : Inc a : r = a", "Dim a : a = ""5"" : Inc a : r = a", "Dim a : a = ""x"" : Inc a : r = a")
    S k
Next
OnPurpose "Dim a() : Other a : r = a"
OnPurpose "ReDim a(1) : Other a : r = a"

Title "properties"
Class Props
    Private m(3, 3)
    Private s
    Public Default Property Get Item(i, j)
        If IsObject(m(i, j)) Then Set Item = m(i, j) Else Item = m(i, j)
    End Property
    Public Property Let Item(i, j, v)
        m(i, j) = v
    End Property
    Public Property Set Item(i, j, v)
        Set m(i, j) = v
    End Property
    Public Property Get OnlyGet
        OnlyGet = 1
    End Property
    Public Property Let OnlyLet(v)
        If IsObject(v) Then Set s = v Else s = v
    End Property
    Public Property Set OnlySet(v)
        Set s = v
    End Property
    Public Function Fn(a)
        Fn = a
    End Function
    Public Sub Su(a)
        s = a
    End Sub
    Public Function None
        None = "none"
    End Function
    Public Property Get State
        If IsObject(s) Then State = TypeName(s) Else State = s
    End Property
    Public Property Get Early
        Early = 1
        Exit Property
        Early = 2
    End Property
End Class
For Each k In Array("p(1, 2) = 5 : r = p(1, 2) & p.Item(1, 2)", "p.Item(1, 2) = 5 : r = p(1, 2)", "Set p(1, 2) = New Plain : r = TypeName(p(1, 2))", "p(1, 2) = New Plain : r = TypeName(p(1, 2))", "Set p(1, 2) = 5", "p(1) = 5", "r = p(1)", "r = p", "p = 5 : r = TypeName(p)", "p.OnlyGet = 5", "Set p.OnlyGet = p", "r = p.OnlyGet(1)", "r = p.OnlyLet", "p.OnlyLet = 5 : r = p.State", "p.OnlyLet = New Plain : r = p.State", "Set p.OnlyLet = New Plain : r = p.State", "p.OnlySet = 5 : r = p.State", "Set p.OnlySet = New Plain : r = p.State", "p.OnlySet = New Plain : r = p.State", "Set p.OnlySet = 5", "Set p.OnlySet = Nothing : r = p.State", "p.Fn(1) = 2", "p.Su = 5 : r = p.State", "p.Su(5) : r = p.State", "p.Su 5 : r = p.State", "Call p.Su(5) : r = p.State", "r = p.Su(5)", "r = p.Fn", "r = p.Fn(1, 2)", "p.Fn", "p.Fn 1 : r = 1", "r = p.None", "r = p.None()", "r = p.None(1)", "p.None : r = 1", "r = p.Early", "p.nosuch = 5", "Set p.nosuch = p", "r = p.nosuch", "p.nosuch 1", "r = p.s", "p.s = 5", "r = p.m(1, 1)", "p.State = 1", "With p : .OnlyLet = 3 : r = .State & .Fn(4) : End With", "With p : .Item(1, 1) = 3 : r = .Item(1, 1) : End With", "With p : r = .nosuch : End With", "r = p.Item(1, 2) & ""x""", "r = p.Item(9, 9)", "r = TypeName(p.Item(1, 2))", "Dim q : Set q = p : q.OnlyLet = 7 : r = p.State", "r = (p Is p) & (p Is Nothing)", "r = IsEmpty(p.State)", "r = p.Fn(p.Fn(p.OnlyGet + 1))", "r = p.fN(3) & P.STATE", "r = Eval(""p.Fn(2)"")", "Execute ""p.OnlyLet = 4"" : r = p.State")
    S "Dim p : Set p = New Props : " & k
Next

Title "objects where a value is wanted"
Class Plain
    Public p
End Class
Class Valued
    Public p
    Public Default Property Get Value
        Value = p
    End Property
End Class
Class Chained
    Public Default Property Get Value
        Set Value = New Valued
    End Property
End Class
Class NeedsArg
    Public Default Property Get Value(x)
        Value = x
    End Property
End Class
Class Taker
    Public got
    Public Property Let Prop(x)
        got = TypeName(x)
    End Property
    Public Property Set Prop2(x)
        got = "set " & TypeName(x)
    End Property
    Public field
    Public Default Property Get Item(i)
        Item = i
    End Property
    Public Property Let Item(i, x)
        got = i & TypeName(x)
    End Property
End Class
Dim o1, o2, o3, o4, tk : Set o1 = New Plain : Set o2 = New Valued : o2.p = 5 : Set o3 = New Chained : Set o4 = New NeedsArg : Set tk = New Taker
For Each k In Array("o1", "o2", "o3", "o4", "fso", "Nothing", "d", "re", "tk", "sh", "fso.GetFolder(""C:\"")", "Err")
    S "d.RemoveAll : d(""k"") = " & k & " : r = TypeName(d(""k""))"
    S "Dim q(1) : q(0) = " & k & " : r = TypeName(q(0))"
    S "Dim q : q = " & k & " : r = TypeName(q)"
    S "o1.p = " & k & " : r = TypeName(o1.p)"
    S "tk.Prop = " & k & " : r = tk.got"
    S "tk(3) = " & k & " : r = tk.got"
    S "d.RemoveAll : d.Add ""k"", " & k & " : r = TypeName(d(""k""))"
    S "r = " & k & " & ""x"""
    S "r = " & k & " + 1"
    S "r = CStr(" & k & ")"
    S "r = (" & k & " = 5)"
    S "r = Len(" & k & ")"
    S "r = IsNumeric(" & k & ") & IsEmpty(" & k & ") & IsNull(" & k & ") & IsDate(" & k & ")"
    S "r = VarType(" & k & ")"
    S "If " & k & " Then r = 1 Else r = 2"
    S "Dim q : q = Array(" & k & ") : r = TypeName(q(0))"
    S "For Each r In " & k & " : Exit For : Next : r = TypeName(r)"
    S "r = fso.BuildPath(""a"", " & k & ")"
    S "Select Case " & k & " : Case 5 : r = ""five"" : Case Else : r = ""else"" : End Select"
    S "Dim q : q = Array(1,2,3,4,5,6,7) : r = q(" & k & ")"
Next
S "Set tk.Prop2 = o1 : r = tk.got"
S "tk.Prop2 = o1 : r = tk.got"
S "Set tk.Prop = o1 : r = tk.got"
S "Set tk.field = o1 : r = TypeName(tk.field)"
S "Set o1.p = Nothing : r = TypeName(o1.p)"
S "Set r = 5"
S "Set r = Empty"
S "Set r = Null"
S "r = o4(7)"
S "r = o4"
S "r = o2(7)"
S "r = o2.p(7)"
S "o2.p = Array(1, 2) : r = o2.p(1)"
S "o2.p = Array(1, 2) : o2.p(1) = 9 : r = o2.p(1)"
S "r = o1.nope"
S "o1.nope = 5"
S "o1.nope"
S "o1 = 5 : r = TypeName(o1)"
Set o1 = New Plain
' A variable that gets something made of one of its own elements.
For Each k In Array("q = Array(1, 2) : q = q(1) : r = q", "q = Array(1, 2) : q = CStr(q(1)) : r = q", "q = Split(""x=1;y=2"", "";"") : q = Split(q(0), ""="") : r = q", "q = Array(o1) : q = TypeName(q(0)) : r = q", "q = Array(o1) : Set q = q(0) : r = TypeName(q)", "q = Array(Array(1, 2)) : q = q(0) : r = q", "q = Array(1, 2) : q = q(0) + q(1) : r = q", "q = Array(1, 2) : q = UBound(q) : r = q")
    OnPurpose "Dim q : " & k
Next

Title "text next to a number"
For Each k In Array("Select Case ""abc"" : Case 5", "x = ""abc"" : Select Case x : Case 5", "x = ""abc"" : y = 5 : Select Case x : Case y", "x = ""abc"" : y = 5 : Select Case y : Case x", "x = ""abc"" : Select Case 5 : Case x", "Select Case 5 : Case ""abc""", "x = 5 : Select Case x : Case ""abc""", "x = ""5"" : Select Case x : Case 5", "x = ""5"" : y = 5 : Select Case x : Case y", "x = 5 : Select Case x : Case ""5""", "x = """" : Select Case x : Case 0", "x = """" : Select Case x : Case 5", "Select Case x : Case 0", "Select Case x : Case """"", "x = Null : Select Case x : Case 5", "x = True : Select Case x : Case ""abc""", "x = True : Select Case x : Case -1", "x = #1/2/2020# : Select Case x : Case ""abc""", "x = #1/2/2020# : Select Case x : Case 5", "x = ""abc"" : Select Case x : Case 5, ""abc""", "x = ""abc"" : Select Case True : Case x = ""abc""", "x = Array(1) : Select Case x : Case 5", "x = 5 : Select Case x : Case Array(1)", "On Error Resume Next : x = ""abc"" : Select Case x : Case 5", "On Error Resume Next : x = 5 : Select Case x : Case ""abc""")
    S "Dim x, y : " & k & " : r = ""in"" : Case Else : r = ""else"" : End Select : r = r & Err.Number : Err.Clear"
Next
For Each k In Array("""abc"" = 5", "5 = ""abc""", "x = 5", "5 = x", "x = n", "n = x", "x = ""ABC""", "x < 5", "x > 5", "x > n", "n = ""abc""", "n < ""abc""", "x = True", "True = x", "x = #1/2/2020#", "x = Empty", "x = 5.5", "CStr(5) = 5", "CStr(5) = n", "x & """" = 5")
    S "Dim x, n : x = ""abc"" : n = 5 : r = (" & k & ")"
Next

Title "For Each over all sorts"
For Each k In Array("5", """abc""", "Empty", "Null", "Nothing", "o1", "fso", "re", "sh", "d", "Array()", "Array(1)", "d.Keys", "sh.Environment(""Volatile"")", "Err", "e1")
    S "r = """" : For Each x In " & k & " : r = r & ""*"" : Next : r = r & TypeName(x)"
    S "On Error Resume Next : r = """" : For Each x In " & k & " : r = r & ""*"" : Next : r = Len(r) & "" "" & Err.Number : Err.Clear"
Next
S "On Error Resume Next : r = """" : For Each x In 5 : r = r & Err.Number & ""*"" : Next : r = r & Err.Number : Err.Clear"
S "On Error Resume Next : r = """" : For x = 1 To ""a"" : r = r & Err.Number & ""*"" : Next : r = r & Err.Number : Err.Clear"
S "On Error Resume Next : r = """" : With 5 : r = r & Err.Number & ""*"" : End With : r = r & Err.Number : Err.Clear"
S "On Error Resume Next : r = """" : Do While ""a"" : r = r & Err.Number & ""*"" : Exit Do : Loop : r = r & Err.Number : Err.Clear"
S "On Error Resume Next : r = """" : Select Case 1/0 : Case 1 : r = r & ""one"" : Case Else : r = r & ""else"" : End Select : r = r & Err.Number : Err.Clear"

Title "patterns"
re.Global = True
S "re.Pattern = ""(a)|(b)"" : r = """" : For Each x In re.Execute(""ab"") : r = r & TypeName(x.SubMatches(0)) & TypeName(x.SubMatches(1)) & x.SubMatches.Count : Next"
S "re.Pattern = ""(a)?(b)?c"" : r = re.Replace(""abc c bc"", ""[$1|$2]"")"
S "re.Pattern = ""(?:(a)|b)*"" : r = """" : For Each x In re.Execute(""ab"") : r = r & x.Length & ""["" & x.SubMatches(0) & ""]"" : Next"
S "re.Pattern = ""(a*)*"" : r = """" : For Each x In re.Execute(""aab"") : r = r & x.FirstIndex & "","" & x.Length & ""["" & x.SubMatches(0) & ""]"" : Next"
S "re.Pattern = ""(z)((a+)?(b+)?(c))*"" : r = """" : For Each x In re.Execute(""zaacbbbcac"") : r = r & x.Value : For i = 0 To x.SubMatches.Count - 1 : r = r & ""["" & x.SubMatches(i) & ""]"" : Next : Next"
S "re.Pattern = ""(?=(a+))a*b\1"" : r = """" : For Each x In re.Execute(""baaabac"") : r = r & x.Value & x.SubMatches(0) : Next"
S "re.Pattern = ""(.*?)a(?!(a+)b\2c)\2(.*)"" : r = """" : For Each x In re.Execute(""baaabaac"") : r = r & x.Value & ""["" & x.SubMatches(0) & ""]["" & x.SubMatches(1) & ""]["" & x.SubMatches(2) & ""]"" : Next"
S "re.Pattern = ""\bfoo\b"" : r = re.Replace(""foo foob "" & ChrW(233) & ""foo foo"" & ChrW(233), ""x"")"
S "re.Pattern = ""$"" : r = re.Replace(""a"" & vbCrLf & ""b"", ""x"")"
S "re.Pattern = """" : r = re.Replace(""abc"", ""-"")"
S "re.Pattern = ""x*"" : r = re.Replace(""abxc"", ""-"")"
S "re.Pattern = ""a{2}"" : r = re.Replace(""aaaaa"", ""-"")"
S "re.Pattern = ""a{,2}"" : r = re.Replace(""aaa a{,2}"", ""-"")"
S "re.Pattern = ""[]a]"" : r = re.Replace(""]a"", ""-"")"
S "re.Pattern = ""[^]"" : r = re.Replace(""ab"", ""-"")"
S "re.Pattern = ""\x41\u0042\103\cA"" : r = re.Test(""ABC"" & Chr(1))"
S "re.Pattern = ""(?<n>a)"" : r = re.Test(""a"")"
S "re.Pattern = ""(?<=a)b"" : r = re.Test(""ab"")"
S "re.Pattern = ""a++"" : r = re.Test(""a"")"
S "re.Pattern = ""\1(a)"" : r = re.Replace(""aa"", ""-"")"
S "re.Pattern = ""(a)\2"" : r = re.Replace(""a"" & Chr(2), ""-"")"
S "re.Pattern = ""a"" : r = re.Replace(""a"", ""$0$1$&$$$x"")"
S "re.Pattern = ""(a)"" : r = re.Replace(""a"", ""$01$10$2$1"")"

Title "a function that makes the replacement"
Function RxAll(m, a, b, at, whole)
    RxAll = "[" & m & "|" & TypeName(a) & a & "|" & TypeName(b) & b & "|" & TypeName(at) & at & "|" & whole & "]"
End Function
Function RxThree(m, at, whole)
    RxThree = "<" & m & at & Len(whole) & ">"
End Function
Function RxDollar(m, at, whole)
    RxDollar = "$&$1$$"
End Function
Function RxNumber(m, at, whole)
    RxNumber = at / 2
End Function
Function RxNothing(m, at, whole)
End Function
Function RxFails(m, at, whole)
    RxFails = 1 / 0
End Function
Function RxOne(m)
    RxOne = "<" & m & ">"
End Function
Sub RxSub(m, at, whole)
    k = k & m
End Sub
Class RxClass
    Public Default Function Make(m, at, whole)
        Make = "(" & m & ")"
    End Function
End Class
S "re.Pattern = ""(a)(b)?"" : r = re.Replace(""xab ay"", GetRef(""RxAll""))"
For Each x In Array("RxThree", "RxDollar", "RxNumber", "RxNothing", "RxFails", "RxOne")
    S "re.Pattern = ""[ab]"" : r = re.Replace(""xab ay"", GetRef(""" & x & """))"
Next
S "k = """" : re.Pattern = ""[ab]"" : r = re.Replace(""xab ay"", GetRef(""RxSub"")) & k"
S "re.Pattern = ""[ab]"" : re.Global = False : r = re.Replace(""xab ay"", GetRef(""RxThree"")) : re.Global = True"
S "re.Pattern = ""nosuch"" : r = re.Replace(""xab ay"", GetRef(""RxOne""))"
S "re.Pattern = ""[ab]"" : r = re.Replace(""xab ay"", New RxClass)"
S "Dim f : Set f = GetRef(""RxThree"") : re.Pattern = ""[ab]"" : r = re.Replace(""xab ay"", f)"
OnPurpose "Dim b : b = True : re.Pattern = ""[ab]"" : r = re.Replace(""xab"", b)"

Title "patterns and Null"
re.Global = True
For Each k In Array("Null", "Empty", "5", "True", "1.5", "o1", "Nothing", "Array(1)")
    S "re.Pattern = ""."" : r = re.Test(" & k & ")"
    S "re.Pattern = ""."" : r = re.Replace(" & k & ", ""x"")"
    If k <> "Nothing" And k <> "Array(1)" Then S "re.Pattern = ""."" : r = re.Replace(""abc"", " & k & ")"      ' VBScript itself crashes on Nothing
    S "re.Pattern = ""."" : r = re.Execute(" & k & ").Count"
    S "re.Pattern = " & k & " : r = re.Pattern"
    S "re.Global = " & k & " : r = re.Global"
    S "r = fso.GetFileName(" & k & ")"
    S "r = fso.FileExists(" & k & ")"
    S "r = sh.ExpandEnvironmentStrings(" & k & ")"
    S "d.RemoveAll : d.Add " & k & ", 1 : r = d.Exists(" & k & ") & TypeName(d.Keys()(0))"
Next
