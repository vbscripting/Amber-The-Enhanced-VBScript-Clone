' difftest7.vbs

' Round 7 -- in bulk: numbers, dates and locales, a few thousand values that are
' made up by the same little generator on both sides.
' run_tests.abs runs this pair and compares the two; by hand it is
'   cscript //nologo difftest7.vbs > vbs7.txt
'   amber.exe difftest7.abs > abs7.txt
Option Explicit
Dim i, j, k, x, y, z, s, line, big, lc, item

Sub Title(t)
    WScript.Echo ""
    WScript.Echo "=== " & t & " ==="
End Sub
' The value of an expression, or the number of the error it raises.
Function V(e)
    Dim r
    On Error Resume Next
    Err.Clear
    r = Eval(e)
    If Err.Number <> 0 Then
        V = "error " & Err.Number
    Else
        V = Show(r)
    End If
    Err.Clear
End Function
Function Show(r)
    Dim i, c, t, p
    If IsNull(r) Then
        Show = "Null"
        Exit Function
    End If
    t = CStr(r) : p = ""
    For i = 1 To Len(t)
        c = AscW(Mid(t, i, 1))
        If c < 32 Or c > 126 Then
            p = p & "<" & Hex(c) & ">"
        Else
            p = p & Mid(t, i, 1)
        End If
    Next
    Show = Left(TypeName(r), 3) & " " & p
End Function
' One line: what it is about, and what a list of expressions gives for it.
Sub L(what, list)
    Dim e, t
    t = what & "  ->  "
    For Each e In list
        t = t & V(e) & " | "
    Next
    WScript.Echo t
End Sub

Dim seed : seed = 20261229.0
Function Dice
    seed = seed * 16807.0
    seed = seed - Int(seed / 2147483647.0) * 2147483647.0
    Dice = seed / 2147483647.0
End Function
' Above 2,147,483,647 Amber counts on where VBScript stops; that is no news here.
Function HexOf(n)
    If Abs(n) > 2147483647 Then
        HexOf = "big"
    Else
        HexOf = Hex(n)
    End If
End Function

Title "numbers: text, rounding, conversion"
big = Array(1E-12, 1E-9, 1E-6, 0.0001, 0.001, 0.01, 0.1, 1, 10, 100, 1000, 10000, 1000000, 100000000, 1E11, 1E13, 1E15, 1E17, 1E40, 1E200)
For i = 1 To 400
    x = (Dice - 0.5) * big(Int(Dice * 20))
    L "n" & i, Array("x", "CSng(x)", "x / 3", "x * x", "Round(x, 2)", "Round(x)", "Int(x)", "Fix(x)", "CInt(x)", "CLng(x)", "CCur(x)", "FormatNumber(x, 3)", "HexOf(x)", "CStr(CDbl(CStr(x)) = x)")
Next
Title "numbers: decimals that are hard to round"
For Each x In Array(0.5, 1.5, 2.5, 0.05, 0.15, 0.25, 0.35, 1.005, 2.675, 1.045, 5.015, 8.345, 1234.5675, 0.0005, 0.125, 0.375, 1.115, 2.345, 9.995, 99.995, 0.045, 1E15, 123456789.125, 4.35, 0.285, 1.255, -0.5, -1.5, -2.5, -1.005, -2.675, -0.004, 0.0049999)
    L "r " & x, Array("Round(x)", "Round(x, 1)", "Round(x, 2)", "Round(x, 3)", "FormatNumber(x)", "FormatNumber(x, 0)", "FormatNumber(x, 1)", "FormatNumber(x, 3)", "FormatPercent(x, 1)", "FormatCurrency(x, 2)", "CCur(x)", "CInt(x)", "CSng(x)", "FormatNumber(x, 2, 0, -1, 0)")
Next
Title "numbers: functions"
For i = 1 To 60
    x = (Dice - 0.3) * Array(1, 10, 100, 1000)(i Mod 4)
    L "f" & i, Array("x", "Sin(x)", "Cos(x)", "Tan(x)", "Atn(x)", "Exp(x / 10)", "Log(Abs(x))", "Sqr(Abs(x))", "Sgn(x)", "Abs(x)", "2 ^ x", "x ^ 3", "Abs(x) ^ 0.5", "x \ 3", "x Mod 7", "CSng(x) + CSng(0.1)", "CSng(x) * 3", "CCur(x) * CCur(1.1)", "CCur(x) / 3")
Next
Title "types of results"
s = Array("CByte(200)", "CInt(300)", "CLng(40000)", "CSng(1.5)", "CDbl(2.5)", "CCur(3.25)", "True", "Empty", "Null", """12""", "CDate(5.5)", "CByte(0)")
For i = 0 To 11
    For j = 0 To 11
        x = Eval(s(i)) : y = Eval(s(j))
        L s(i) & " with " & s(j), Array("x + y", "x - y", "x * y", "x / y", "x \ y", "x Mod y", "x ^ y", "x & y", "x And y", "x Or y", "x Xor y", "x Eqv y", "x Imp y", "x = y", "x < y", "x >= y")
    Next
    x = Eval(s(i))
    If i <> 7 Then L "alone " & s(i), Array("-x", "Not x", "Abs(x)", "Sgn(x)", "Int(x)", "Fix(x)", "Round(x)", "Hex(x)", "Oct(x)", "CStr(x)", "CBool(x)", "CByte(x)", "CInt(x)", "CLng(x)", "CSng(x)", "CDbl(x)", "CCur(x)", "CDbl(CDate(x))", "IsNumeric(x)", "IsDate(x)", "VarType(x)", "Len(x)")
Next

Title "dates"
For i = 1 To 150
    x = CDate(Int(Dice * 80000 - 10000) + Int(Dice * 86400) / 86400)
    y = CDate(Int(Dice * 80000 - 10000) + Int(Dice * 86400) / 86400)
    j = Int(Dice * 400) - 200
    L "d" & i, Array("CDbl(x) * 86400", "x", "FormatDateTime(x, 1)", "FormatDateTime(x, 2)", "FormatDateTime(x, 3)", "FormatDateTime(x, 4)", "Year(x)", "Month(x)", "Day(x)", "Hour(x)", "Minute(x)", "Second(x)", "Weekday(x)", "Weekday(x, 2)", "DatePart(""ww"", x)", "DatePart(""ww"", x, 2, 2)", "DatePart(""ww"", x, 2, 3)", "DatePart(""y"", x)", "DatePart(""q"", x)", "CDbl(DateValue(x))", "CDate(CStr(x)) = x")
    L "e" & i, Array("DateAdd(""yyyy"", j, x)", "DateAdd(""q"", j, x)", "DateAdd(""m"", j, x)", "DateAdd(""ww"", j, x)", "DateAdd(""d"", j, x)", "DateAdd(""h"", j, x)", "DateAdd(""n"", j, x)", "DateAdd(""s"", j, x)", "DateDiff(""yyyy"", x, y)", "DateDiff(""q"", x, y)", "DateDiff(""m"", x, y)", "DateDiff(""ww"", x, y)", "DateDiff(""ww"", x, y, 2)", "DateDiff(""w"", x, y)", "DateDiff(""d"", x, y)", "DateDiff(""h"", x, y)", "DateDiff(""n"", x, y)", "DateDiff(""s"", x, y)", "x - y", "x > y")
Next

For Each lc In Array(2067, 1033, 1043, 2057, 1031, 1036, 1040, 3082, 1053, 1041)
    Title "locale " & lc
    k = SetLocale(lc)
    x = 1234567.891 : y = DateSerial(2020, 3, 4) + TimeSerial(13, 5, 9)
    L "formats", Array("x", "-0.5", "FormatNumber(x)", "FormatNumber(-x, 1)", "FormatNumber(-0.5, 2, -1, -1)", "FormatCurrency(x)", "FormatCurrency(-x)", "FormatCurrency(-5, 2, -1, -1)", "FormatPercent(0.1234)", "FormatPercent(-0.1234)", "CCur(x)", "CSng(2.5)")
    L "dates", Array("y", "FormatDateTime(y, 1)", "FormatDateTime(y, 2)", "FormatDateTime(y, 3)", "FormatDateTime(y, 4)", "MonthName(3)", "MonthName(3, True)", "WeekdayName(1)", "WeekdayName(1, True)", "WeekdayName(7, False, 0)", "Weekday(y, 0)", "DateValue(y)", "TimeValue(y)", "CDate(0.5)")
    For Each s In Array("1.5", "1,5", "1.234,5", "1,234.5", "1 234", "1'234", "1.2.3", "1,2,3", "12.34.56", "$5", "5%", "1e3", "1d3", "1E+3", "&H10", "&O10", "+5", "- 5", "5-", "(5)", ".5", ",5", "5.", " 5 ", "5 5", "1e400", "abc", "", "-", "0x10", "1_000", "1e", "&H", "--5", "12:30", "Infinity", "True", "1.000.000", "1,000,000", "00012", "1/2")
        L "number [" & s & "]", Array("CDbl(s)", "IsNumeric(s)", "CInt(s)", "CCur(s)", "CSng(s)", "s + 0")
    Next
    For Each s In Array("1/2/2020", "31/12/2020", "12/31/2020", "2020/12/31", "2020-02-03", "1-2-2020", "1.2.2020", "1/2/20", "1/2", "13/1", "1 2 2020", "3 feb 2020", "feb 3, 2020", "February 3 2020", "3 maart 2020", "maart 2020", "feb 2020", "3 okt 2020", "12:30", "12:30:45", "1:30 PM", "13:30 PM", "1 PM", "24:00", "12.30", "1/2/2020 12:30", "12:30 1/2/2020", "2020-02-03T10:00:00", "2020-02-30", "30/2/2020", "0/1/2020", "1/2/2020 25:00", "20200203", "1/1/100", "1/1/99", "1/1/29", "1/1/30", "1/1/10000", "monday 3 february 2020", "3-feb-2020", "3-2-20 1:02:03 am", "12:30:45.5", "1:2", "5", "5.5", "a", "")
        L "date [" & s & "]", Array("CDbl(CDate(s))", "IsDate(s)", "CDbl(DateValue(s))", "CDbl(TimeValue(s))")
    Next
    x = Array("a", "B", ChrW(233), ChrW(201), "e", "z", ChrW(223), "ss", "a-b", "ab", "A b", "co-op", "coop", ChrW(246), "o", "1", "10", "2", "_", ChrW(322), "l", ChrW(198), "ae", "", " ", ChrW(12354), ChrW(12450), ChrW(65313))
    line = ""
    For i = 0 To UBound(x)
        For j = 0 To UBound(x)
            line = line & Mid("<=>", StrComp(x(i), x(j), 1) + 2, 1)
        Next
    Next
    WScript.Echo "text compare " & line
    L "case", Array("UCase(ChrW(233) & ChrW(223) & ""i"" & ChrW(305) & ChrW(255) & ChrW(322))", "LCase(ChrW(201) & ""I"" & ChrW(304) & ChrW(376) & ChrW(321) & ChrW(931))", "InStr(1, ""stra"" & ChrW(223) & ""e"", ""SS"", 1)", "InStr(1, ""caf"" & ChrW(233), ChrW(201), 1)", "Replace(""aAbB"", ""a"", ""x"", 1, -1, 1)", "InStrRev(""aAbB"", ""a"", -1, 1)", "Asc(ChrW(8364))", "Asc(ChrW(322))", "AscW(Chr(128))", "Chr(163)")
Next
k = SetLocale(0)

Title "text in bulk"
For i = 1 To 200
    s = ""
    For j = 1 To Int(Dice * 12)
        s = s & Mid("abcABC ,;.-01" & ChrW(233) & ChrW(8364), Int(Dice * 15) + 1, 1)
    Next
    y = Mid("abcABC ,", Int(Dice * 8) + 1, 1) : k = Int(Dice * 14) : z = Int(Dice * 6)
    L "t" & i, Array("s", "y", "Left(s, k)", "Right(s, k)", "Mid(s, k)", "Mid(s, k, z)", "InStr(s, y)", "InStr(k, s, y)", "InStr(k, s, y, 1)", "InStrRev(s, y)", "InStrRev(s, y, k)", "InStrRev(s, y, k, 1)", "Replace(s, y, ""#"")", "Replace(s, y, ""#"", k)", "Replace(s, y, ""#"", 1, z, 1)", "Join(Split(s, y), ""|"")", "UBound(Split(s, y, z))", "Join(Split(s, y, z, 1), ""|"")", "Trim(s)", "LTrim(s)", "RTrim(s)", "StrReverse(s)", "UCase(s)", "LCase(s)", "StrComp(s, y)", "StrComp(s, y, 1)", "s < y", "Escape(s)", "Len(s)", "String(z, y)", "Join(Filter(Split(s, y), ""a"", True, 1), ""|"")", "IsNumeric(s)", "IsDate(s)")
Next
