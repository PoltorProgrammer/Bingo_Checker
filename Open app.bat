@echo off
rem Double-click to open the Bingo Checker in your browser.
rem Keep this window open while you use the page; close it to stop.
title Bingo Checker server
python "%~dp0tools\serve.py"
if errorlevel 1 (
  echo.
  echo Something went wrong - is Python installed?
  pause
)
