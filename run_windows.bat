@echo off
cd /d "%~dp0"
where pyw >nul 2>nul && (start "" pyw list_maker.py) || (start "" pythonw list_maker.py)
