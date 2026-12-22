@echo off
python "%~dp0to_md_saf.py" %*
if errorlevel 1 pause
