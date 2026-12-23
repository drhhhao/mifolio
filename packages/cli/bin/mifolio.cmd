@echo off
rem mifolio launcher for the packaged Windows app: <install>\resources\cli\mifolio.cmd
setlocal
set ELECTRON_RUN_AS_NODE=1
"%~dp0..\..\Mifolio.exe" "%~dp0mifolio.cjs" %*
endlocal
