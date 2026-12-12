@echo off
rem Opens sort-gui.ps1 as administrator. Windows asks for UAC approval every time.
set "SORT_GUI=%~dp0sort-gui.ps1"
powershell -NoProfile -WindowStyle Hidden -Command "try { Start-Process powershell.exe -Verb RunAs -ErrorAction Stop -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File ' + [char]34 + $env:SORT_GUI + [char]34) } catch { exit 1 }"
