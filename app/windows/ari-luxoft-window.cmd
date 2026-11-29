@echo off
rem What the Start menu shortcut starts: the guided run in a window that stays open until a key is pressed.
title ARI Luxoft
call "%~dp0ari-luxoft.cmd" %*
echo.
pause
