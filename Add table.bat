@echo off
rem Double-click to open the "Add table" window.
python "%~dp0tools\add_table.py"
if errorlevel 1 (
  echo.
  echo Something went wrong - is Python installed and "pip install -r requirements.txt" done?
  pause
)
