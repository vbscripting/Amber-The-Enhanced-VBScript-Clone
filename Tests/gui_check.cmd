@echo off
rem Shows every kind of window Amber has and asks whether it looked right.
rem Two minutes; the answers go to results_gui.txt.
cd /d "%~dp0"
start "" "..\Install\amberw.exe" gui_check.abs
