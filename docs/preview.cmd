@echo off
setlocal
rem Run the documentation preview in an isolated uv environment. No change to the project environment.
uv run --no-project --with-requirements "%~dp0requirements.txt" python "%~dp0preview.py" --open
if errorlevel 1 pause
