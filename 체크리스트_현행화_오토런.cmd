@echo off
rem Double-click to open the run window. An xlsx dropped on this icon is filled in.
where pythonw >nul 2>nul
if errorlevel 1 goto console
start "" pythonw -I "%~dp0autorun.pyw" %*
goto :eof
:console
python -I "%~dp0autorun.pyw" %*
