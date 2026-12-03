@echo off
REM Double-click to open the Transcript tool. You can also drag PDF files onto this file.
cd /d "%~dp0"
py transcript_to_csv.py %*
if errorlevel 1 pause
