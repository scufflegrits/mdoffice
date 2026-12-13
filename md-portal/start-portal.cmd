@echo off
rem Starts md-portal and opens it in the browser. Double-click this file, or make a desktop shortcut to it.
where py >nul 2>nul && (start "md-portal" /min py -3 "%~dp0server.py") || (start "md-portal" /min python "%~dp0server.py")
