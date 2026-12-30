@echo off
rem Runs all tests: Amber against itself, and against the real VBScript.
rem Takes a few minutes; the outcome is in results.txt afterwards. If Excel and Word are
rem on this PC they are started as well, without a window, and closed again.
cd /d "%~dp0"
"..\Install\amber.exe" run_tests.abs
pause
